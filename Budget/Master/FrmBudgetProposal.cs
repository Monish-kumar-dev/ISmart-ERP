using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;
using System.Data.OleDb;
namespace SWOT_MFG
{
    public partial class FrmBudgetProposal : Form
    {
        List<int> clickableRows = new List<int>();

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        private static bool NoDataInExcel = false;
        static DataTable xlsDt = new DataTable();
        DataTable PageDt = new DataTable();

        int _intIncNo;
        String StrAction, ErrorResult;
        public FrmBudgetProposal()
        {
            InitializeComponent();
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
            if (MdlAuto.BomApprove == 1)
            {
               // DisplayProposalhd();
              
                BtnSubmit.Enabled = false;
                BtnCan.Enabled = false;
                BtnProcess.Enabled = false;
                //TpFlowProcess.SelectedTab =Add;
                //flowgrid.Enabled = true;
             
                DataGrid grid = new DataGrid();
                Txtlocationname.Enabled = false;
                TxtlocationCode.Enabled = false;
                TxtCostcenterName.Enabled = false;
                TxtmaincategoryName.Enabled = false;
                ((Control)this.TpEdit).Enabled = false;
                TpLedgerControl.TabPages.Remove(TpEdit);
                BtnBrowse.Enabled = false;
                BtnImport.Enabled = false;
               
            }
            else
            {

                BtnSubmit.Enabled = true;
                BtnCan.Enabled = true;
                BtnProcess.Enabled = true;
                Txtlocationname.Enabled = true;
                TxtlocationCode.Enabled = true;
                TxtCostcenterName.Enabled = true;
                TxtmaincategoryName.Enabled = true;
                ((Control)this.TpEdit).Enabled = true;
                
                SW.SWRowHeaderNoComp(GrdTrial);
                SW.SetFunctionalrights("Budget", "Budget Proposal");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtFinancialYear.Text = SW.AccountYear();
                if (MdlAuto.Budget == 0)
                {
                    LblProposalYear.Visible = false;
                    CmbProposalyear.Visible = false;
                }
                else if (MdlAuto.Budget == 1)
                {
                    LblProposalYear.Visible = true;
                    CmbProposalyear.Visible = true;
                    Combobox();
                }
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                CodeGen();
                if (BtnSubmit.Text == "&Submit")
                {
                    lblFilePath.Visible = true;
                    txtFilePath.Visible = true;
                    txtFilePath.Clear();

                }
                BtnBrowse.Enabled = true;
                BtnImport.Enabled = true;
                //FillGrid("ShowAll");

            }
          
        }
        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_BudgetProposalHd", "IncNo", "", "", "", "");
            TxtCode.Text = Convert.ToString(string.Format("{0:D3}", _intIncNo));
            TxtFinancialYear.Text = MdlAuto.StrAccYear;

        }
        private void Combobox()
        {
            CmbProposalyear.Items.Clear();
            CmbProposalyear.Items.Add(MdlAuto.StrAccYearNew.Substring(0, 4));
            CmbProposalyear.Items.Add(MdlAuto.StrAccYearNew.Substring(5, 4));
        }

      

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                         //  SW.SWComSearch("select distinct  LocationCode,LocationName from  Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct  c.LocationCode,c.LocationName from Tbl_Location c  where 1=1 ", "Location", "c.LocationCode", "c.LOcationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CostCenter":
                     //   SW.SWComSearch("select distinct   A.CostCenterCode,b.CostCenterName from Tbl_LedgerMappinghd A,Tbl_CostCenter B,Tbl_LedgerMappingDt c where a.CostCenterCode=b.CostCenterCode  and a.LedgerMapCode=c.LedgerMapCode and  c.CostCenterAccess<>'' and A.CostCenterCategoryCode='" + TxtmaincategoryName.Text + "' and A.CostCenterCode not in(select distinct CostCenterCode from Tbl_BudgetProposalHd where LocationCode='" + TxtlocationCode.Text + "' and CostCenterCategoryCode='" + TxtmaincategoryName.Text + "' and accyear='" + MdlAuto.StrAccYear + "' )  and a.accyear='" + MdlAuto.StrAccYear + "'", "CostCenter", "CostCenterCode", "CostCenterName", this, "where", "CostCenter Code", "CostCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select  distinct a.DepartmentCode,c.DepartmentName  from Tbl_ExpenseMapping a inner join Tbl_DepartmentMaster c on a.DepartmentCode=c.DepartmentCode  where 1=1 ", "CostCenter", "a.DepartmentCode", "c.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          break;
                 
                      case "MainGroup":
                       //   SW.SWComSearch("select distinct b.CostCategoryCode ,a.CostCenterCategoryCode  from  Tbl_LedgerMappinghd A,Tbl_CostCategory b where a.CostCenterCategoryCode=b.CostCategoryName and a.accyear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtlocationCode.Text + "' ", "MainGroup", "b.CostCategoryCode", "a.CostCenterCategoryCode", this, "where", "CostcenterCategory Code", "CostcenterCategory Name ", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          SW.SWComSearch("select distinct  c.CostCategoryCode,d.CostCategoryName from Tbl_LedgerMappingdt a,Tbl_CostCenterLocation b,Tbl_CostCenter c,Tbl_CostCategory d where a.CostCenterAccess=b.CostCentercode  and   b.CostCentercode=c.CostCenterCode  and c.CostCategoryCode=d.CostCategoryCode and b.LocationCode='" + TxtlocationCode.Text + "' ", "MainGroup", "c.CostCategoryCode", "d.CostCategoryName", this, "where", "CostcenterCategory Code", "CostcenterCategory Name ", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          break;
                      case "SLocation":
                          string str = "  select Distinct a.LocationCode,d.LocationName from  Tbl_BudgetProposalHd a,Tbl_departmentMaster b ,tbl_Location d where a.CostCenterCode=b.DepartmentCode    and a.locationCode=d.LocationCode  and a.FinancialYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtSRoleCode.Text != "")
                          {
                              str = str + "and" + " " + "a.MainCategory=" + "'" + TxtsMainCateCode.Text + "'";
                          }
                          if (TxtSCostCenterName.Text != "")
                          {
                              str = str + "and" + " " + "a.CostCenterCode=" + "'" + TxtsCostcenteCode.Text + "'";
                          }

                        SW.SWComSearch(str, "SLocation", " a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                          break;
                      case "EditCostCenter":
                          string str1 = "  select Distinct a.CostCenterCode,b.DepartmentName from  Tbl_BudgetProposalHd a,Tbl_departmentMaster b ,tbl_Location d where a.CostCenterCode=b.DepartmentCode    and a.locationCode=d.LocationCode  and a.FinancialYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtSLocationName.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                          }
                          if (TxtSRoleCode.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.MainCategory=" + "'" + TxtsMainCateCode.Text + "'";
                          }

                          SW.SWComSearch(str1, "EditCostCenter", " a.CostCenterCode", "b.DepartmentName", this, "where", "CostCenter Code ", "CostCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                          break;
                      case "Code":
                          string str2 = "  select Distinct a.MainCategory,c.CostCategoryName from  Tbl_BudgetProposalHd a,Tbl_CostCenter b ,Tbl_departmentMaster c,tbl_Location d where a.CostCenterCode=b.DepartmentCode   and a.MainCategory =c.CostCategoryCode and a.locationCode=d.LocationCode  and a.FinancialYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtsLocationCode.Text != "")
                          {
                              str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                          }
                          if (TxtSCostCenterName.Text != "")
                          {
                              str2 = str2 + "and" + " " + "a.CostCenterCode=" + "'" + TxtsCostcenteCode.Text + "'";
                          }

                          SW.SWComSearch(str2, "Code", "a.MainCategory", "c.CostCategoryName", this, "where", "MainCategory Code ", "MainCategory Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":

                        TxtlocationCode.Text = FrmView.listvar;
                        Txtlocationname.Text = FrmView.ListSubVar;
                         break;
                    case "CostCenter":
                         TxtCostcenterCode.Text = FrmView.listvar;
                         TxtCostcenterName.Text = FrmView.ListSubVar;
                         break;
                    case "Code":
                         TxtSRoleCode.Text = FrmView.ListSubVar;
                         TxtsMainCateCode.Text = FrmView.listvar;
                         break;
                    case "MainGroup":
                         TxtmaincategoryCode.Text = FrmView.listvar;
                         TxtmaincategoryName.Text = FrmView.ListSubVar;
                         break;
                    case "EditCostCenter":
                         TxtsCostcenteCode.Text = FrmView.listvar;
                         TxtSCostCenterName.Text = FrmView.ListSubVar;
                         break;
                    case "SLocation":
                         TxtsLocationCode.Text = FrmView.listvar;
                         TxtSLocationName.Text = FrmView.ListSubVar;
                         break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Budget", "Budget Proposal");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

       

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdTrial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (SW.ValidateForm(this))
                {
                    if (!ChkRepeatDataFour("Tbl_BudgetProposalhd", "MainCategory", TxtmaincategoryCode.Text, "CostCenterCode", TxtCostcenterCode.Text, "FinancialYear", TxtFinancialYear.Text, "LocationCode", TxtlocationCode.Text))
                    {
                        MessageBox.Show(TxtCostcenterName.Text + " is already Exist for this Category", SW.strCompanyName);
                        return;
                    }

                  
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (MdlAuto.Budget == 1)
                            {
                                if (CmbProposalyear.Text == "")
                                {
                                    MessageBox.Show("Proposal Year Should not be Empty", SW.strCompanyName);
                                    CmbProposalyear.Focus();
                                    return;
                                }
                            }
                            // Process("");
                            Process1("");
                            // subtotal();
                            subtotal1();
                        }
                    
                
                }
            }

          
            

        }


        private void subtotal()
        {
            if (MdlAuto.Budget == 0)
            {
                string AccYear = MdlAuto.StrAccYear;
                GrdTrial.Subtotal(AggregateEnum.Clear);
                GrdTrial.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 2, "Total");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 3, "Apr-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 4, "May-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Jun-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Jul-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Aug-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Sep-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Oct-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Nov-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Dec-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Jan-'" + AccYear.Substring(7, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Feb-'" + AccYear.Substring(7, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Mar-'" + AccYear.Substring(7, 2) + "'");
            }
            else if (MdlAuto.Budget == 1)
            {
                string AccYear = CmbProposalyear.Text;
                GrdTrial.Subtotal(AggregateEnum.Clear);
                GrdTrial.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 2, "Total");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 3, "Jan-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 4, "Feb-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Mar-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Apr-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 7, "May-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Jun-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Jul-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Aug-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Sep-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Oct-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Nov-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Dec-'" + AccYear.Substring(2, 2) + "'");
             
            }
            
           
        }
        private void subtotal1()
        {
            if (MdlAuto.Budget == 0)
            {
                string AccYear = MdlAuto.StrAccYear;
                GrdTrial.Subtotal(AggregateEnum.Clear);
                GrdTrial.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 5, "Total");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Apr-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 7, "May-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Jun-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Jul-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Aug-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Sep-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Oct-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Nov-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Dec-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Jan-'" + AccYear.Substring(7, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 16, "Feb-'" + AccYear.Substring(7, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 17, "Mar-'" + AccYear.Substring(7, 2) + "'");
            }
            else if (MdlAuto.Budget == 1)
            {
                string AccYear = CmbProposalyear.Text;
                GrdTrial.Subtotal(AggregateEnum.Clear);
                GrdTrial.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 5, "Total");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Jan-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Feb-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Mar-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Apr-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 10, "May-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Jun-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Jul-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Aug-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Sep-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Oct-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 16, "Nov-'" + AccYear.Substring(2, 2) + "'");
                GrdTrial.Subtotal(AggregateEnum.Sum, 0, -1, 17, "Dec-'" + AccYear.Substring(2, 2) + "'");
              
            }

        }
        private void Process(string Code)
        {
           
           
            bool readonlyFlag = false;
            clickableRows = new List<int>();
            GrdTrial.Rows = 1;
            DataTable DtMainGroup = new DataTable();
            DataTable DtMatchedAccounts = new DataTable();

            DtMainGroup = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetMainGroup", MdlAuto.StrAccYear, "", "", "", "", "", "");
        
                     if (DtMainGroup.Rows.Count > 0)
                     {

                GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTrial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
              
                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.None;
                GrdTrial.AllowFreezing = AllowFreezingEnum.None;
                GrdTrial.AllowSorting = AllowSortingEnum.None;
                if (MdlAuto.Budget == 0)
                {
                    string AccYear = MdlAuto.StrAccYear;
                    GrdTrial[0, 0] = "Account Code";
                    GrdTrial[0, 1] = "Account Name";
                    GrdTrial[0, 2] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 3] = "May-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 4] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 5] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 6] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 7] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 8] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 9] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 10] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 11] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 12] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 13] = "Mar-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 14] = "Proposed Amount";
                }
                else if (MdlAuto.Budget == 1)
                {
                    string AccYear = CmbProposalyear.Text;
                    GrdTrial[0, 0] = "Account Code";
                    GrdTrial[0, 1] = "Account Name";
                    GrdTrial[0, 2] = "Jan-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 3] = "Feb-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 4] = "Mar-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 5] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 6] = "May-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 7] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 8] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 9] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 10] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 11] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 12] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 13] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                 
                    GrdTrial[0, 14] = "Proposed Amount";
                }
                GrdTrial.set_ColWidth(0, 250);
                GrdTrial.set_ColWidth(1, 300);
                GrdTrial.set_ColWidth(2, 100);
                GrdTrial.set_ColWidth(3, 100);
                GrdTrial.set_ColWidth(4, 100);
                GrdTrial.set_ColWidth(5, 100);
                GrdTrial.set_ColWidth(6, 100);
                GrdTrial.set_ColWidth(7, 100);
                GrdTrial.set_ColWidth(8, 100);
                GrdTrial.set_ColWidth(9, 100);
                GrdTrial.set_ColWidth(10, 100);
                GrdTrial.set_ColWidth(11, 100);
                GrdTrial.set_ColWidth(12, 100);
                GrdTrial.set_ColWidth(13, 100);
                GrdTrial.set_ColWidth(14, 150);
                GrdTrial.OutlineCol = 0;
                int j = 0;
                         /*
                for (int w = 0; w < DtMainGroup.Rows.Count; w++)
                {
                    GrdTrial.Rows = GrdTrial.Rows + 1;
                    GrdTrial[GrdTrial.Rows - 1, 0] = DtMainGroup.Rows[w]["MainGroup"].ToString();
                   
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, true);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.LightCoral);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Black);
                    DataTable DtSchCategory = new DataTable();
                    DtSchCategory = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetCategory", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), "", "", "");

                    
                    if (DtSchCategory.Rows.Count > 0)
                    {

                        int Count = 0;
                        for (int i = 0; i < DtSchCategory.Rows.Count; i++)
                        {
                           
                            GrdTrial.Rows = GrdTrial.Rows + 1;
                      
                            GrdTrial[GrdTrial.Rows - 1, 0] = "I" + " " + DtSchCategory.Rows[i]["SchCategory"].ToString();
                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Cyan);

                            DataTable DtGroupHead = new DataTable();
                            DtGroupHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetGroupHeadName", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");

                            if (DtGroupHead.Rows.Count > 0)
                            {
                                for (int n = 0; n < DtGroupHead.Rows.Count; n++)
                                {
                                    if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                    GrdTrial[GrdTrial.Rows - 1, 0] = "II" + " " + DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString();
                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DeepSkyBlue);


                                    DataTable DtAccHead = new DataTable();
                                    DtAccHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccHead", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), "");

                                    if (DtAccHead.Rows.Count > 0)
                                    {
                                        for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                        {
                                          //  if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                            GrdTrial.Rows = GrdTrial.Rows + 1;
                                            GrdTrial[GrdTrial.Rows - 1, 0] = "III" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                           // GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Violet);

                                            DataTable DtAccCode = new DataTable();

                                            DtAccCode = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccCode", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), DtAccHead.Rows[k]["AccHead"].ToString());

                                            if (DtAccCode.Rows.Count > 0)
                                            {
                                                for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                                {
                                                  //  if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                                    if (BtnSubmit.Text == "&Update")
                                                    {
                                                        DataTable DtCheckUpdate = new DataTable();
                                                        DtCheckUpdate = BL.SelectBudgetProposal("", "", "", "SelectDt", "", "", "", Code, "", "", "");
                                                        if (DtCheckUpdate.Rows.Count > 0)
                                                        {
                                                            for (int u = 0; u < DtCheckUpdate.Rows.Count; u++)
                                                            {
                                                               // string Acchead = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                if (DtAccCode.Rows[S]["AccCode"].ToString() == DtCheckUpdate.Rows[u]["AccCode"].ToString() && DtAccCode.Rows[S]["AccHead"].ToString() == DtCheckUpdate.Rows[u]["AccHead"].ToString())
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                    if (MdlAuto.Budget == 0)
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 3] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 4] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                    }
                                                                    else if (MdlAuto.Budget == 1)
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 3] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 4] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                    }
                                                                    GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["ProposedAmount"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                                    GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                }
                                                                else
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                    //GrdTrial[GrdTrial.Rows - 1, 2] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 3] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 4] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 5] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 6] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 7] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 8] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 9] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 10] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 11] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 12] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 13] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 14] = "0.00";
                                                                    GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                                    GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                    
                                                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                                }
                                                            }
                                                        }
                                                        else
                                                        {

                                                            GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                            GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                        }

                                                    }
                                                    else
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                        GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }

                                                }
                                            }

                                        }
                                    }
                                }
                            }
                            else
                            {
                                DataTable DtAccHead = new DataTable();
                                DtAccHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccHead1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");

                                if (DtAccHead.Rows.Count > 0)
                                {
                                    for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                    {
                                        if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                        GrdTrial.Rows = GrdTrial.Rows + 1;
                                        GrdTrial[GrdTrial.Rows - 1, 0] = "II" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                        GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Violet);
                                        DataTable DtAccCode = new DataTable();
                                        DtAccCode = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccCode1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", DtAccHead.Rows[k]["AccHead"].ToString());

                                        if (DtAccCode.Rows.Count > 0)
                                        {
                                            for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                            {

                                                if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                GrdTrial.Rows = GrdTrial.Rows + 1;
                                                if (BtnSubmit.Text == "&Update")
                                                {
                                                    DataTable DtCheckUpdate = new DataTable();
                                                    DtCheckUpdate = BL.SelectBudgetProposal("", "", "", "SelectDt", "", "", "", Code, "", "", "");
                                                    if (DtCheckUpdate.Rows.Count > 0)
                                                    {
                                                        for (int u = 0; u < DtCheckUpdate.Rows.Count; u++)
                                                        {
                                                            if (DtAccCode.Rows[S]["AccCode"].ToString() == DtCheckUpdate.Rows[u]["AccCode"].ToString() && DtAccHead.Rows[k]["AccHead"].ToString() == DtCheckUpdate.Rows[u]["AccHead"].ToString())
                                                                {

                                                          
                                                                GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                if (MdlAuto.Budget == 0)
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 3] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 4] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                }
                                                                else if (MdlAuto.Budget == 1)
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 3] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 4] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                 
                                                                }
                                                                GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["ProposedAmount"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                                GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                            }
                                                            else
                                                            {
                                                                GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                            }
                                                        }


                                                    }
                                                    else
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                        GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }
                                                }
                                                else
                                                {
                                                    GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 15] = "Applicable";
                                                    GrdTrial[GrdTrial.Rows - 1, 16]=DtAccHead.Rows[k]["AccHead"].ToString();
                                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                }

                                            }
                                        }
                                    }
                                }
                            }
                            //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);


                        }
                    }
                }*/
                    //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);


                }








           // }



           // }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTrial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTrial.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void GrdTrial_Click(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtlocationCode_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtlocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                    FrmV.ShowDialog(this);
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
              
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

        private void TxtCostcenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        //if (TxtmaincategoryName.Text != "")
                        //{
                            Callsearch("CostCenter");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                            FrmV.ShowDialog(this);
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please Specify the Main Category", SW.strCompanyName);
                        //    return;
                        //}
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostcenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (TxtmaincategoryName.Text != "")
                    //{
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please Specify the Main Category", SW.strCompanyName);
                    //    return;
                    //}
                }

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

        private void TxtCostcenterName_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtmaincategoryName.Text != "")
            //{
                Callsearch("CostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    MessageBox.Show("Please Specify the Main Category", SW.strCompanyName);
            //    return;
            //}
        }

        private void TxtCostcenterName_Leave(object sender, EventArgs e)
        {
            lblCost.Visible = true;
        }

        private void TxtCostcenterName_Enter(object sender, EventArgs e)
        {
            lblCost.Visible = false;
        }

        private void CmbCostCentercategory_Enter(object sender, EventArgs e)
        {
           // ComboFill();

        }

        private void GrdTrial_BeforeEdit(object sender, RowColEventArgs e)
        {
            if (MdlAuto.BomApprove == 0)
            {

                if (GrdTrial.GetCellStyle(e.Row, e.Col) != null && GrdTrial.GetCellStyle(e.Row, e.Col).BackColor == Color.White)
                {
                    e.Cancel = false;
                }
                else
                {
                    e.Cancel = true;
                }
            }
            else
            {
                e.Cancel = true;
            }
            

        }

        private void GrdTrial_CellChanged(object sender, RowColEventArgs e)
        {

        }

        private void FillGrid(string Type)
        {
            FlxGrdRoleMaster.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type == "ShowAll")
            {
                dt = BL.SelectBudgetProposal("","","","FillGrid","","","","","","","");
            }
           
            else
            {
                dt = BL.SelectBudgetProposal(TxtsLocationCode.Text,TxtsMainCateCode.Text,TxtsCostcenteCode.Text,"Process",CmbsProposalYear.Text, "","","","","","");
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdRoleMaster.Rows.Add();

                    FlxGrdRoleMaster[i + 1, 1] = dt.Rows[i]["BudgetProposalCode"].ToString();
                    FlxGrdRoleMaster[i + 1, 2] = dt.Rows[i]["CostCategoryName"].ToString();
                    FlxGrdRoleMaster[i + 1, 3] = dt.Rows[i]["CostCenterName"].ToString();
                    FlxGrdRoleMaster[i + 1, 4] = dt.Rows[i]["RevNo"].ToString();
                    FlxGrdRoleMaster[i + 1, 7] = dt.Rows[i]["LocationCode"].ToString();

                }
            }
           
                SW.SWRowHeaderNocomp(FlxGrdRoleMaster);
            
        }

        private void GrdTrial_Click_1(object sender, EventArgs e)
        {
           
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
                if (ChkReverseData("This Proposal ", "Tbl_BudgetProApproval", "BudgetProposalCode", TxtlocationCode.Text + TxtCode.Text + "/" + TxtFinancialYear.Text, "RevNo", txtCustRev.Text, "Budget Proposal Approval") == false)
                {
                    return;
                }

                if (ChkRev.Checked == true && TxtRevRec.Text.TrimStart() == "")
                {
                    MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                    TxtRevRec.Focus();
                    return;
                }

             
            }
            if (SW.ValidateForm(this))
            {
                if (StrAction == "Save")
                {
                    if (!ChkRepeatDataFour("Tbl_BudgetProposalhd", "MainCategory", TxtmaincategoryCode.Text, "CostCenterCode", TxtCostcenterCode.Text, "FinancialYear", TxtFinancialYear.Text, "LocationCode", TxtlocationCode.Text))
                    {
                        MessageBox.Show(TxtCostcenterName.Text + " is already Exist for this Category", SW.strCompanyName);
                        return;
                    }
                  
                }


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                

                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtlocationCode.Text + TxtCode.Text + "/" + TxtFinancialYear.Text;
      
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("BudgetProposalCode", typeof(string)));
             DtData.Columns.Add(new DataColumn("Acchead", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Apr", typeof(double)));
            DtData.Columns.Add(new DataColumn("May", typeof(double)));
            DtData.Columns.Add(new DataColumn("Jun", typeof(double)));
            DtData.Columns.Add(new DataColumn("Jul", typeof(double)));
            DtData.Columns.Add(new DataColumn("Aug", typeof(double)));
            DtData.Columns.Add(new DataColumn("Sep", typeof(double)));
            DtData.Columns.Add(new DataColumn("Oct", typeof(double)));
            DtData.Columns.Add(new DataColumn("Nov", typeof(double)));
            DtData.Columns.Add(new DataColumn("Dec", typeof(double)));
            DtData.Columns.Add(new DataColumn("Jan", typeof(double)));
            DtData.Columns.Add(new DataColumn("Feb", typeof(double)));
            DtData.Columns.Add(new DataColumn("Mar", typeof(double)));
            DtData.Columns.Add(new DataColumn("ProposedAmount", typeof(double)));
            //DtData.Columns.Add(new DataColumn("SlNo", typeof(Int16)));

            for (int i = 1; i < GrdTrial.Rows; i++)
            {
                
                    if (MdlAuto.Budget == 0)
                    {
                        

                            DRow = DtData.NewRow();
                            DRow["BudgetProposalCode"] = TxtCode.Text;
                            DRow["Acchead"] = Convert.ToString(GrdTrial[i, 19]);
                            DRow["AccCode"] = Convert.ToString(GrdTrial[i, 3]);
                            DRow["AccName"] = Convert.ToString(GrdTrial[i, 4]);
                            if (Convert.ToString(GrdTrial[i, 5]) != "")
                            {
                                DRow["Apr"] = Convert.ToDouble(GrdTrial[i, 5]);
                            }
                            else
                            {
                                DRow["Apr"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 6]) != "")
                            {
                                DRow["May"] = Convert.ToDouble(GrdTrial[i, 6]);
                            }
                            else
                            {
                                DRow["May"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 7]) != "")
                            {
                                DRow["Jun"] = Convert.ToDouble(GrdTrial[i, 7]);
                            }
                            else
                            {
                                DRow["Jun"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 8]) != "")
                            {
                                DRow["Jul"] = Convert.ToDouble(GrdTrial[i, 8]);
                            }
                            else
                            {
                                DRow["Jul"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 9]) != "")
                            {
                                DRow["Aug"] = Convert.ToDouble(GrdTrial[i, 9]);
                            }
                            else
                            {
                                DRow["Aug"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 10]) != "")
                            {
                                DRow["Sep"] = Convert.ToDouble(GrdTrial[i, 10]);
                            }
                            else
                            {
                                DRow["Sep"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 11]) != "")
                            {
                                DRow["Oct"] = Convert.ToDouble(GrdTrial[i, 11]);
                            }
                            else
                            {
                                DRow["Oct"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 12]) != "")
                            {
                                DRow["Nov"] = Convert.ToDouble(GrdTrial[i, 12]);
                            }
                            else
                            {
                                DRow["Nov"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 13]) != "")
                            {
                                DRow["Dec"] = Convert.ToDouble(GrdTrial[i, 13]);
                            }
                            else
                            {
                                DRow["Dec"] = "0.00";
                            }

                            if (Convert.ToString(GrdTrial[i, 14]) != "")
                            {
                                DRow["Jan"] = Convert.ToDouble(GrdTrial[i, 14]);
                            }
                            else
                            {
                                DRow["Jan"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 15]) != "")
                            {
                                DRow["Feb"] = Convert.ToDouble(GrdTrial[i, 15]);
                            }
                            else
                            {
                                DRow["Feb"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 16]) != "")
                            {
                                DRow["Mar"] = Convert.ToDouble(GrdTrial[i, 16]);
                            }
                            else
                            {
                                DRow["Mar"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 17]) != "")
                            {
                                DRow["ProposedAmount"] = Convert.ToDouble(GrdTrial[i, 17]);
                            }
                            else
                            {
                                DRow["ProposedAmount"] = "0.00";
                            }


                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;



                        
                    }
                    else if (MdlAuto.Budget == 1)
                    {
                       

                            DRow = DtData.NewRow();
                            DRow["BudgetProposalCode"] = TxtCode.Text;
                            DRow["Acchead"] = Convert.ToString(GrdTrial[i, 19]);
                            DRow["AccCode"] = Convert.ToString(GrdTrial[i, 3]);
                            DRow["AccName"] = Convert.ToString(GrdTrial[i, 4]);


                            if (Convert.ToString(GrdTrial[i, 5]) != "")
                            {
                                DRow["Jan"] = Convert.ToDouble(GrdTrial[i, 5]);
                            }
                            else
                            {
                                DRow["Jan"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 6]) != "")
                            {
                                DRow["Feb"] = Convert.ToDouble(GrdTrial[i, 6]);
                            }
                            else
                            {
                                DRow["Feb"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 7]) != "")
                            {
                                DRow["Mar"] = Convert.ToDouble(GrdTrial[i, 7]);
                            }
                            else
                            {
                                DRow["Mar"] = "0.00";
                            }

                            if (Convert.ToString(GrdTrial[i, 8]) != "")
                            {
                                DRow["Apr"] = Convert.ToDouble(GrdTrial[i, 8]);
                            }
                            else
                            {
                                DRow["Apr"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 9]) != "")
                            {
                                DRow["May"] = Convert.ToDouble(GrdTrial[i, 9]);
                            }
                            else
                            {
                                DRow["May"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 10]) != "")
                            {
                                DRow["Jun"] = Convert.ToDouble(GrdTrial[i, 10]);
                            }
                            else
                            {
                                DRow["Jun"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 11]) != "")
                            {
                                DRow["Jul"] = Convert.ToDouble(GrdTrial[i, 11]);
                            }
                            else
                            {
                                DRow["Jul"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 12]) != "")
                            {
                                DRow["Aug"] = Convert.ToDouble(GrdTrial[i, 12]);
                            }
                            else
                            {
                                DRow["Aug"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 13]) != "")
                            {
                                DRow["Sep"] = Convert.ToDouble(GrdTrial[i, 13]);
                            }
                            else
                            {
                                DRow["Sep"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 14]) != "")
                            {
                                DRow["Oct"] = Convert.ToDouble(GrdTrial[i, 14]);
                            }
                            else
                            {
                                DRow["Oct"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 15]) != "")
                            {
                                DRow["Nov"] = Convert.ToDouble(GrdTrial[i, 15]);
                            }
                            else
                            {
                                DRow["Nov"] = "0.00";
                            }
                            if (Convert.ToString(GrdTrial[i, 16]) != "")
                            {
                                DRow["Dec"] = Convert.ToDouble(GrdTrial[i, 16]);
                            }
                            else
                            {
                                DRow["Dec"] = "0.00";
                            }

                           
                            if (Convert.ToString(GrdTrial[i, 17]) != "")
                            {
                                DRow["ProposedAmount"] = Convert.ToDouble(GrdTrial[i, 17]);
                            }
                            else
                            {
                                DRow["ProposedAmount"] = "0.00";
                            }


                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;



                        
                    }
                


            }
            int RevisionNo;
            if (ChkRev.Checked == true)
            {
                RevisionNo = 1;
            }
            else
            {
                RevisionNo = 0;
            }

            if (DtAllocate.Rows.Count == 0)
            {
                MessageBox.Show("No Data's found",SW.strCompanyName);
                return;
            }
            DtInsert = BL.BudgetProposal(com, TxtFinancialYear.Text, TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, TxtCode.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, txtCustRev.Text, RevisionNo, txtRevDt.Text,TxtRevRec.Text,CmbProposalyear.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Budget Proposal Code" + " " + TxtCode.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdTrial.Rows = 1;
                SW.SetFunctionalrights("Budget", "Budget Proposal");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ChkRev.Visible = false;
                CodeGen();
                Clear();
                if (BtnSubmit.Text == "&Submit")
                {
                    lblFilePath.Visible = true;
                    txtFilePath.Visible = true;
                    txtFilePath.Clear();
                }
                BtnBrowse.Enabled = true;
                BtnProcess.Enabled = true;
                BtnImport.Enabled = true;
                CmbProposalyear.SelectedIndex = -1;
                Combobox();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void DisplayHeaderTable(string Code)
        {

            DataTable DT = new DataTable();
            DT = BL.SelectBudgetProposal("","","","SelectHd","","","",Code,"","","");
            if (DT.Rows.Count > 0)
            {
                TxtmaincategoryCode.Text = DT.Rows[0]["MainCategory"].ToString();
                TxtmaincategoryName.Text = DT.Rows[0]["CostCategoryName"].ToString();
                TxtCostcenterCode.Text = DT.Rows[0]["CostCenterCode"].ToString();
                TxtCostcenterName.Text = DT.Rows[0]["CostCenterName"].ToString();
                DataTable DTREv = BL.SelectBudgetProposal("", "", "", "RevNo", "", "", "", Code, "", "", "");  
                txtCustRev.Text = DTREv.Rows[0][0].ToString();
                CmbProposalyear.Text = DT.Rows[0]["ProposalYear"].ToString();
                
            }

        }
        private void FlxGrdRoleMaster_MouseClick(object sender, MouseEventArgs e)
        {

            int CurrentRow = FlxGrdRoleMaster.Row;
            int CurrentRow1 = FlxGrdRoleMaster.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) != "")
                {
                    if (FlxGrdRoleMaster.ColSel == 5)
                    {
                        //SW.SetFunctionalrights("Admin", "Role Master");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Budget", "Budget Proposal");
                        SW.SWFormButtonStatus(this, "Update");
                        TxtlocationCode.Text = Convert.ToString(FlxGrdRoleMaster[CurrentRow, 7]);
                        Txtlocationname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "locationCode", TxtlocationCode.Text);
                        string sp = (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtCode.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtlocationCode.Text.ToString().Length));
                        TxtFinancialYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                        //Process(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                       // subtotal();
                        Process1(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                        subtotal1();
                        ChkRev.Visible = true;
                        TpLedgerControl.SelectedTab = TpAdd;
                        //TxtRoleName.Enabled = false;
                        FlxGrdRoleMaster.Col = 1;
                        if (BtnSubmit.Text == "&Update")
                        {
                            Clear();

                        }
                        lblFilePath.Visible = false;
                        txtFilePath.Visible = false;
                        txtFilePath.Clear();
                        BtnBrowse.Enabled = false;
                        BtnImport.Enabled = false;
                        BtnProcess.Enabled = false;

                    }
                    else if (FlxGrdRoleMaster.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Budget", "Budget Proposal");
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (ChkReverseData("This Proposal ", "Tbl_BudgetProApproval", "BudgetProposalCode", (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1])), "RevNo", (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 4])), "Budget Proposal Approval") == true)
                        {
                          if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectBudgetProposal(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]),"","", "Delete", "", "", "", "","","","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                FlxGrdRoleMaster.Col = 1;
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                   
                                    FillGrid("ShowAll");
                                    SW.SWCntrlsClear(this);
                                    GrdTrial.Rows = 1;
                                    SW.SetFunctionalrights("Budget", "Budget Proposal");
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    CodeGen();
                                    TxtSRoleCode.Focus();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            FlxGrdRoleMaster.Col = 1;
                       }
                    }
                }
            }
        }

        private void Clear()
        {
            if (BtnSubmit.Text == "&Submit")
            {
               
                Txtlocationname.Enabled = true;
                TxtlocationCode.Enabled = true;
                TxtCostcenterName.Enabled = true;
                TxtmaincategoryName.Enabled = true;

            }
            else
            {
              
                Txtlocationname.Enabled = false;
                TxtlocationCode.Enabled = false;
                TxtmaincategoryName.Enabled = false;
                TxtCostcenterName.Enabled = false;
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {

            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {

                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdTrial.Rows = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Budget", "Budget Proposal");
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CodeGen();
                    ChkRev.Visible = false;
                    //TxtPreparedByName.Text = MdlAuto.StrUserName;
                    Clear();
                    if (BtnSubmit.Text == "&Submit")
                    {
                        lblFilePath.Visible = true;
                        txtFilePath.Visible = true;
                        txtFilePath.Clear();
                    }
                    BtnBrowse.Enabled = true;
                    BtnImport.Enabled = true;
                    BtnProcess.Enabled = true;
                    CmbProposalyear.SelectedIndex = -1;
                    Combobox();

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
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
                _retChk = false;
                MessageBox.Show(Msg +  " moved to " + Msg1, SW.SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        private void TxtPreparedByCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TpLedgerControl_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TpLedgerControl.SelectedTab.Text == "Edit")
            {
                TxtSRoleCode.Clear();
                FillGrid("ShowAll");
                DataTable dt = new DataTable();
                dt = BL.SelectBudgetProposal("", "", "", "Year", "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    CmbsProposalYear.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmbsProposalYear.Items.Add(dt.Rows[i]["ProposalYear"].ToString());
                    }
                }
            
            }
            else
            {

                //if (StrAction == "Cancel")
                //{
                //    StrAction = "Save";
                //    BtnSubmit.Text = "&Submit";
                //}

                   
            }
        }

        private void TxtSRoleCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Code");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRoleCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtSRoleCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void TxtSRoleCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRoleCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }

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

        private void button1_Click(object sender, EventArgs e)
        {
           
                FillGrid("Process");
            
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSRoleCode.Clear();
            TxtsMainCateCode.Clear();
            TxtsCostcenteCode.Clear();
            TxtSCostCenterName.Clear();
            TxtsLocationCode.Clear();
            TxtSLocationName.Clear();
            FillGrid("ShowAll");
        }

        private void CmbCostCentercategory_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtmaincategoryName_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtlocationCode.Text != "")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Specify the Location", SW.strCompanyName);
                }
            }
           
        }

        private void TxtmaincategoryName_Leave(object sender, EventArgs e)
        {
            label15.Visible = false;
        }

        private void TxtmaincategoryName_Enter(object sender, EventArgs e)
        {
            label15.Visible = true;
        }

        private void TxtmaincategoryName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (TxtlocationCode.Text != "")
                            {
                                Callsearch("MainGroup");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                                FrmV.ShowDialog(this);
                            }
                            else
                            {
                                MessageBox.Show("Please Specify the Location", SW.strCompanyName);
                            }

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }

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

        private void TxtmaincategoryName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if (TxtlocationCode.Text != "")
                        {
                            Callsearch("MainGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Please Specify the Location", SW.strCompanyName);
                        }

                    }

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

        private void TxtmaincategoryName_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdTrial.Rows = 1;
                GrdTrial.Cols = 20;
            }
        }

        private void GrdTrial_AfterEdit(object sender, RowColEventArgs e)
        {
            Gettotal();
        }

        private void Gettotal()
        {
            try
            {

                for (int i = 1; i < GrdTrial.Rows; i++)
                {
                    //if (!String.IsNullOrEmpty(Convert.ToString(GrdTrial[i, 18])))
                    //{
                        double sum = 0.00;
                        double temp = 0.00;
                        for (int j = 5; j < 17; j++)
                        {
                            temp = 0.00;
                            if (Double.TryParse(Convert.ToString(GrdTrial[i, j]), out temp))
                            {
                                GrdTrial[i, j] = String.Format("{0:0.00}", temp);
                            }
                            sum += temp;
                        }
                        GrdTrial[i, 17] = String.Format("{0:0.00}", sum);
                        //subtotal();
                        subtotal1();
                    //}
                }
                chkpercentage();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
      }

        private void GrdTrial_SetupEditor(object sender, RowColEventArgs e)
        {
            ((TextBoxBase)GrdTrial.Editor).MaxLength = 13;
        }

        private void GrdTrial_KeyPressEdit(object sender, KeyPressEditEventArgs e)
        {
            int selectedrow = GrdTrial.Row;
            int selectedcol = GrdTrial.Col;

            try
            {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
                {
                    e.Handled = true;
                }

                if (e.KeyChar == '.' && ((TextBoxBase)GrdTrial.Editor).Text.IndexOf('.') > -1)
                {
                    e.Handled = true;
                }

                int cursorPosLeft = ((TextBoxBase)GrdTrial.Editor).SelectionStart;
                int cursorPosRight = ((TextBoxBase)GrdTrial.Editor).SelectionStart + ((TextBoxBase)GrdTrial.Editor).SelectionLength;

                string result = ((TextBoxBase)GrdTrial.Editor).Text.Substring(0, cursorPosLeft) + e.KeyChar + ((TextBoxBase)GrdTrial.Editor).Text.Substring(cursorPosRight);

                string[] parts = result.Split('.');

                if (parts.Length > 1)
                {

                    if (parts[1].Length > 2 || parts.Length > 2)
                    {
                        if (e.KeyChar != '\b')
                        {
                            e.Handled = true;
                        }

                    }

                }



              


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void chkpercentage()
        {

            int selectedrow = GrdTrial.Row;
            int selectedcol = GrdTrial.Col;

            try
            {
                if (GrdTrial[selectedrow, selectedcol] != null)
                {
                    if (GrdTrial[selectedrow, selectedcol].ToString() == "")
                    {
                        GrdTrial[selectedrow, selectedcol] = 0.00;
                    }
                }
                else
                {
                    if (selectedrow != 1)
                    {
                        GrdTrial[selectedrow, selectedcol] = 0.00;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlxGrdRoleMaster_Click(object sender, EventArgs e)
        {

        }

        private void GrdTrial_LeaveCell(object sender, EventArgs e)
        {
        }
        public bool ChkRepeatDataFour(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, string strFieldName2, string strData2, string strFieldName3, string strData3)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' and " + strFieldName2 + "='" + strData2 + "' and " + strFieldName3 + "='" + strData3 + "' ";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        private void TxtCostcenterName_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdTrial.Rows = 1;
                GrdTrial.Cols = 20;
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                //CodeGen();
                String Com = TxtlocationCode.Text + TxtCode.Text + "/" + TxtFinancialYear.Text;
                DataTable dtH = new DataTable();
                dtH = BL.SelectBudgetProposal("", "", "", "ApprovalPending", TxtFinancialYear.Text, "", "", Com,"","","");
                if (dtH.Rows.Count > 0)
                {
                    if (Convert.ToString(dtH.Rows[0]["ItemCount"]) == "1")
                    {
                        MessageBox.Show("This Budget Proposal Approval Pending", SW.strCompanyName);
                        ChkRev.Checked = false;
                        return;
                    }
                }
              
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                TxtRevRec.Visible = true;
                LblRevRec.Visible = true;
                LblS3.Visible = true;
                DTP1.Visible = true;
                txtRevDt.Visible = true;
               
                DataTable DtRevNo = new DataTable();
                DtRevNo = BL.SelectBudgetProposal("", "", "", "RevNo", "", "", "", Com, "", "", ""); 
                int count = 0;

                for (int i = 0; i < DtRevNo.Rows.Count; i++)
                {
                    if (DtRevNo.Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DtRevNo.Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SW.DatePickerValidation(DTP1);
            }

            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
                LblS3.Visible = false;
            }
        }

        private void TxtSCostCenterName_Enter(object sender, EventArgs e)
        {
            label17.Visible = true;
        }

        private void TxtSCostCenterName_Leave(object sender, EventArgs e)
        {
           label17.Visible = false;
        
        }

        private void TxtSCostCenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditCostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditCostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }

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

        private void TxtSCostCenterName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditCostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_Enter(object sender, EventArgs e)
        {
            label20.Visible = true;
        }

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            label20.Visible = false;
        }

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetProposal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }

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

        //public void DisplayProposalhd()
        //{

        //    DataTable DT = new DataTable();
        //    DT = BL.SelectBudProApproval("FillProposal", MdlAuto.BomPart, MdlAuto.RevNo);
        //    if (DT.Rows.Count > 0)
        //    {
        //        TxtlocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
        //        Txtlocationname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtlocationCode.Text);
        //        TxtmaincategoryCode.Text = DT.Rows[0]["MainCategory"].ToString();
        //        TxtmaincategoryName.Text = SW.SWGet_Name("CostCategoryName", "Tbl_CostCategory", "CostCategoryCode", TxtmaincategoryCode.Text);
        //        TxtCostcenterCode.Text = DT.Rows[0]["CostCenterCode"].ToString();
        //        TxtCostcenterName.Text = SW.SWGet_Name("CostCenterName", "Tbl_CostCenter", "CostCenterCode", TxtCostcenterCode.Text);
        //        DataTable DTREv = BL.SelectBudgetProposal("", "", "", "RevNo", "", "", "", MdlAuto.BomPart, "", "", "");
        //        txtCustRev.Text = DTREv.Rows[0][0].ToString();
        //        TxtFinancialYear.Text = DT.Rows[0]["FinancialYear"].ToString();
        //     }
        //    string sp = (DT.Rows[0]["BudgetProposalCode"].ToString());
        //    string[] sps;
        //    sps = sp.Split("/".ToCharArray());
        //    TxtCode.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtlocationCode.Text.ToString().Length));
        //    StrAction = "Update";
        //    BtnSubmit.Text = "&Update";
        //    SW.SWFormButtonStatus(this, "Update");
        //    //Process(Convert.ToString(DT.Rows[0]["BudgetProposalCode"].ToString()));
        //    //subtotal();
        //    Process1(Convert.ToString(DT.Rows[0]["BudgetProposalCode"].ToString()));
        //    subtotal1();

        //}

        private void Process1(string Code)
        {


            bool readonlyFlag = false;
            clickableRows = new List<int>();
            GrdTrial.Rows = 1;
            GrdTrial.Cols = 20;
           
            DataTable DtMainGroup = new DataTable();
            DataTable DtMatchedAccounts = new DataTable();

            DtMainGroup = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetMainGroup", MdlAuto.StrAccYear, "", "", "", "", "", "");

            if (DtMainGroup.Rows.Count > 0)
            {

                GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTrial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.Columns;
                GrdTrial.AllowFreezing = AllowFreezingEnum.None;
                GrdTrial.AllowSorting = AllowSortingEnum.None;
              

                if (MdlAuto.Budget == 0)
                {
                    string AccYear = MdlAuto.StrAccYear;
                    GrdTrial[0, 0] = "Location";
                    GrdTrial[0, 1] = "Main Category";
                    GrdTrial[0, 2] = "Cost Center";
                    GrdTrial[0, 3] = "Account Code";
                    GrdTrial[0, 4] = "Account Name";
                    GrdTrial[0, 5] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 6] = "May-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 7] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 8] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 9] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 10] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 11] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 12] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 13] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 14] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 15] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 16] = "Mar-'" + AccYear.Substring(7, 2) + "'";
                    GrdTrial[0, 17] = "Proposed Amount";
                    GrdTrial[0, 18] = "Applicable";
                    GrdTrial[0, 19] = "Acc Head";
                }
                else if (MdlAuto.Budget == 1)
                {
                    string AccYear =CmbProposalyear.Text;
                    GrdTrial[0, 0] = "Location";
                    GrdTrial[0, 1] = "Main Category";
                    GrdTrial[0, 2] = "Cost Center";
                    GrdTrial[0, 3] = "Account Code";
                    GrdTrial[0, 4] = "Account Name";
                    GrdTrial[0, 5] = "Jan-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 6] = "Feb-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 7] = "Mar-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 8] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 9] = "May-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 10] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 11] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 12] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 13] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 14] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 15] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 16] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                    GrdTrial[0, 17] = "Proposed Amount";
                    GrdTrial[0, 18] = "Applicable";
                    GrdTrial[0, 19] = "Acc Head";

                }

                GrdTrial.set_ColWidth(0, 230);
                GrdTrial.set_ColWidth(1, 180);
                GrdTrial.set_ColWidth(2, 180);
                GrdTrial.set_ColWidth(3, 250);
                GrdTrial.set_ColWidth(4, 300);
                GrdTrial.set_ColWidth(5, 100);
                GrdTrial.set_ColWidth(6, 100);
                GrdTrial.set_ColWidth(7, 100);
                GrdTrial.set_ColWidth(8, 100);
                GrdTrial.set_ColWidth(9, 100);
                GrdTrial.set_ColWidth(10, 100);
                GrdTrial.set_ColWidth(11, 100);
                GrdTrial.set_ColWidth(12, 100);
                GrdTrial.set_ColWidth(13, 100);
                GrdTrial.set_ColWidth(14, 100);
                GrdTrial.set_ColWidth(15, 100);
                GrdTrial.set_ColWidth(16, 100);
                GrdTrial.set_ColWidth(17, 150);

                GrdTrial.set_ColHidden(0, true);
                GrdTrial.set_ColHidden(1, true);
                GrdTrial.set_ColHidden(2, true);
               //GrdTrial.set_ColHidden(3, true);

                DataTable DtSchCategory = new DataTable();
                DtSchCategory = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetCategory", MdlAuto.StrAccYear, "", "",TxtCostcenterCode.Text, "", "", "");
                if (DtSchCategory.Rows.Count > 0)
                {
                    for (int w = 0; w < DtMainGroup.Rows.Count; w++)
                    {
                        GrdTrial.Rows = GrdTrial.Rows + 1;
                        GrdTrial[GrdTrial.Rows - 1, 3] = DtMainGroup.Rows[w]["ExpenseNo"].ToString();
                        GrdTrial[GrdTrial.Rows - 1, 4] = DtMainGroup.Rows[w]["ExpenseName"].ToString();
                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);

                        DataTable Dt = new DataTable();
                        Dt = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetMainGroupDetail", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["ExpenseName"].ToString(), "", "", "");
                        if (Dt.Rows.Count > 0)
                        {

                            if (MdlAuto.Budget == 0)
                            {

                                //GrdTrial[0, 5] = "Apr-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 6] = "May-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 7] = "Jun-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 8] = "Jul-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 9] = "Aug-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 10] = "Sep-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 11] = "Oct-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 12] = "Nov-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 13] = "Dec-'" + AccYear.Substring(2, 2) + "'";
                                //GrdTrial[0, 14] = "Jan-'" + AccYear.Substring(7, 2) + "'";
                                //GrdTrial[0, 15] = "Feb-'" + AccYear.Substring(7, 2) + "'";
                                //GrdTrial[0, 16] = "Mar-'" + AccYear.Substring(7, 2) + "'";

                                GrdTrial[GrdTrial.Rows - 1, 5] = Convert.ToString(Dt.Rows[0]["Apr"]);
                                GrdTrial[GrdTrial.Rows - 1, 6] = Convert.ToString(Dt.Rows[0]["May"]);
                                //GrdTrial[GrdTrial.Rows - 1, 7] = Convert.ToString(Dt.Rows[0]["Apr"]);

                                GrdTrial[GrdTrial.Rows - 1, 7] = Convert.ToString(Dt.Rows[0]["Jun"]);
                                GrdTrial[GrdTrial.Rows - 1, 8] = Convert.ToString(Dt.Rows[0]["Jul"]);
                                GrdTrial[GrdTrial.Rows - 1, 9] = Convert.ToString(Dt.Rows[0]["Aug"]);
                                GrdTrial[GrdTrial.Rows - 1, 10] = Convert.ToString(Dt.Rows[0]["Sep"]);
                                GrdTrial[GrdTrial.Rows - 1, 11] = Convert.ToString(Dt.Rows[0]["Oct"]);
                                GrdTrial[GrdTrial.Rows - 1, 12] = Convert.ToString(Dt.Rows[0]["Nov"]);
                                GrdTrial[GrdTrial.Rows - 1, 13] = Convert.ToString(Dt.Rows[0]["Dec"]);

                                GrdTrial[GrdTrial.Rows - 1, 14] = Convert.ToString(Dt.Rows[0]["Jan"]);
                                GrdTrial[GrdTrial.Rows - 1, 15] = Convert.ToString(Dt.Rows[0]["Feb"]);
                                GrdTrial[GrdTrial.Rows - 1, 16] = Convert.ToString(Dt.Rows[0]["Mar"]);
                            }
                            else if (MdlAuto.Budget == 1)
                            {
                                GrdTrial[GrdTrial.Rows - 1, 8] = Convert.ToString(Dt.Rows[0]["Apr"]);
                                GrdTrial[GrdTrial.Rows - 1, 9] = Convert.ToString(Dt.Rows[0]["May"]);
                                //GrdTrial[GrdTrial.Rows - 1, 10] = Convert.ToString(Dt.Rows[0]["Apr"]);
                                GrdTrial[GrdTrial.Rows - 1, 10] = Convert.ToString(Dt.Rows[0]["Jun"]);
                                GrdTrial[GrdTrial.Rows - 1, 11] = Convert.ToString(Dt.Rows[0]["Jul"]);
                                GrdTrial[GrdTrial.Rows - 1, 12] = Convert.ToString(Dt.Rows[0]["Aug"]);
                                GrdTrial[GrdTrial.Rows - 1, 13] = Convert.ToString(Dt.Rows[0]["Sep"]);
                                GrdTrial[GrdTrial.Rows - 1, 14] = Convert.ToString(Dt.Rows[0]["Oct"]);
                                GrdTrial[GrdTrial.Rows - 1, 15] = Convert.ToString(Dt.Rows[0]["Nov"]);
                                GrdTrial[GrdTrial.Rows - 1, 16] = Convert.ToString(Dt.Rows[0]["Dec"]);

                                GrdTrial[GrdTrial.Rows - 1, 5] = Convert.ToString(Dt.Rows[0]["Jan"]);
                                GrdTrial[GrdTrial.Rows - 1, 6] = Convert.ToString(Dt.Rows[0]["Feb"]);
                                GrdTrial[GrdTrial.Rows - 1, 7] = Convert.ToString(Dt.Rows[0]["Mar"]);
                            }

                        }

                    }
                }

                /*
               // GrdTrial.OutlineCol = 0;
                int j = 0;
                for (int w = 0; w < DtMainGroup.Rows.Count; w++)
                {
                    GrdTrial.Rows = GrdTrial.Rows + 1;
                    GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                    GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                    GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode . Text + "/" + TxtCostcenterName.Text;
                    GrdTrial[GrdTrial.Rows - 1, 3] = DtMainGroup.Rows[w]["MainGroup"].ToString();

                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, true);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.LightCoral);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Black);
                    DataTable DtSchCategory = new DataTable();
                    DtSchCategory = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetCategory", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), "", "", "");

            
                    if (DtSchCategory.Rows.Count > 0)
                    {

                        int Count = 0;
                        for (int i = 0; i < DtSchCategory.Rows.Count; i++)
                        {

                            GrdTrial.Rows = GrdTrial.Rows + 1;
                            GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                            GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                            GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                            GrdTrial[GrdTrial.Rows - 1, 3] = "I" + " " + DtSchCategory.Rows[i]["SchCategory"].ToString();
                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Cyan);

                            DataTable DtGroupHead = new DataTable();
                            DtGroupHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetGroupHeadName", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");

                            if (DtGroupHead.Rows.Count > 0)
                            {
                                for (int n = 0; n < DtGroupHead.Rows.Count; n++)
                                {
                                    if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                    GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                    GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                    GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                    GrdTrial[GrdTrial.Rows - 1, 3] = "II" + " " + DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString();
                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DeepSkyBlue);


                                    DataTable DtAccHead = new DataTable();
                                    DtAccHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccHead", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), "");

                                    if (DtAccHead.Rows.Count > 0)
                                    {
                                        for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                        {
                                            //  if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                            GrdTrial.Rows = GrdTrial.Rows + 1;
                                            GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                            GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                            GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                            GrdTrial[GrdTrial.Rows - 1, 3] = "III" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                            // GrdTrial[GrdTrial.Rows - 1, 16] = DtAccHead.Rows[k]["AccHead"].ToString();
                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Violet);

                                            DataTable DtAccCode = new DataTable();

                                            DtAccCode = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccCode", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), DtAccHead.Rows[k]["AccHead"].ToString());

                                            if (DtAccCode.Rows.Count > 0)
                                            {
                                                for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                                {
                                                    //  if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                                    if (BtnSubmit.Text == "&Update")
                                                    {
                                                        DataTable DtCheckUpdate = new DataTable();
                                                        DtCheckUpdate = BL.SelectBudgetProposal("", "", "", "SelectDt", "", "", "", Code, "", "", "");
                                                        if (DtCheckUpdate.Rows.Count > 0)
                                                        {
                                                            for (int u = 0; u < DtCheckUpdate.Rows.Count; u++)
                                                            {
                                                                // string Acchead = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                if (DtAccCode.Rows[S]["AccCode"].ToString() == DtCheckUpdate.Rows[u]["AccCode"].ToString() && DtAccCode.Rows[S]["AccHead"].ToString() == DtCheckUpdate.Rows[u]["AccHead"].ToString())
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                    if (MdlAuto.Budget == 0)
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 15] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 16] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                    }
                                                                    else if (MdlAuto.Budget == 1)
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 15] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                        GrdTrial[GrdTrial.Rows - 1, 16] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                     
                                                                    }
                                                                    GrdTrial[GrdTrial.Rows - 1, 17] = DtCheckUpdate.Rows[u]["ProposedAmount"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                                    GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                }
                                                                else
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                                    GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                    //GrdTrial[GrdTrial.Rows - 1, 2] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 3] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 4] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 5] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 6] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 7] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 8] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 9] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 10] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 11] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 12] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 13] = "0.00";
                                                                    //GrdTrial[GrdTrial.Rows - 1, 14] = "0.00";
                                                                    GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                                    GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();

                                                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                                }
                                                            }
                                                        }
                                                        else 
                                                        {
                                                            GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                            GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                            GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                            GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                            GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                        }

                                                    }
                                                    else 
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                        GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }

                                                }
                                            }

                                        }
                                    }
                                }
                            }
                            else
                            {
                                DataTable DtAccHead = new DataTable();
                                DtAccHead = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccHead1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");

                                if (DtAccHead.Rows.Count > 0)
                                {
                                    for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                    {
                                        if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                        GrdTrial.Rows = GrdTrial.Rows + 1;
                                        GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                        GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                        GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                        GrdTrial[GrdTrial.Rows - 1, 3] = "II" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                        GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Violet);
                                        DataTable DtAccCode = new DataTable();
                                        DtAccCode = BL.SelectBudgetProposal(TxtlocationCode.Text, TxtmaincategoryCode.Text, TxtCostcenterCode.Text, "BudgetAccCode1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", DtAccHead.Rows[k]["AccHead"].ToString());

                                        if (DtAccCode.Rows.Count > 0)
                                        {
                                            for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                            {

                                                if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                GrdTrial.Rows = GrdTrial.Rows + 1;
                                                if (BtnSubmit.Text == "&Update")
                                                {
                                                    DataTable DtCheckUpdate = new DataTable();
                                                    DtCheckUpdate = BL.SelectBudgetProposal("", "", "", "SelectDt", "", "", "", Code, "", "", "");
                                                    if (DtCheckUpdate.Rows.Count > 0)
                                                    {
                                                        for (int u = 0; u < DtCheckUpdate.Rows.Count; u++)
                                                        {
                                                            if (DtAccCode.Rows[S]["AccCode"].ToString() == DtCheckUpdate.Rows[u]["AccCode"].ToString() && DtAccHead.Rows[k]["AccHead"].ToString() == DtCheckUpdate.Rows[u]["AccHead"].ToString())
                                                            {

                                                                GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                if (MdlAuto.Budget == 0)
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 15] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 16] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                }
                                                                else if (MdlAuto.Budget == 1)
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 5] = DtCheckUpdate.Rows[u]["Jan"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 6] = DtCheckUpdate.Rows[u]["Feb"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 7] = DtCheckUpdate.Rows[u]["Mar"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 8] = DtCheckUpdate.Rows[u]["Apr"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 9] = DtCheckUpdate.Rows[u]["May"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 10] = DtCheckUpdate.Rows[u]["Jun"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 11] = DtCheckUpdate.Rows[u]["Jul"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 12] = DtCheckUpdate.Rows[u]["Aug"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 13] = DtCheckUpdate.Rows[u]["Sep"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 14] = DtCheckUpdate.Rows[u]["Oct"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 15] = DtCheckUpdate.Rows[u]["Nov"].ToString();
                                                                    GrdTrial[GrdTrial.Rows - 1, 16] = DtCheckUpdate.Rows[u]["Dec"].ToString();
                                                                  
                                                                }
                                                                GrdTrial[GrdTrial.Rows - 1, 17] = DtCheckUpdate.Rows[u]["ProposedAmount"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                                GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                            }
                                                            else
                                                            {
                                                                GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                                GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                            }
                                                        }


                                                    }
                                                    else
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                        GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                        GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }
                                                }
                                                else
                                                {
                                                    GrdTrial[GrdTrial.Rows - 1, 0] = TxtlocationCode.Text + "/" + Txtlocationname.Text;
                                                    GrdTrial[GrdTrial.Rows - 1, 1] = TxtmaincategoryCode.Text + "/" + TxtmaincategoryName.Text;
                                                    GrdTrial[GrdTrial.Rows - 1, 2] = TxtCostcenterCode .Text+ "/" + TxtCostcenterName.Text;
                                                    GrdTrial[GrdTrial.Rows - 1, 3] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 4] = DtAccCode.Rows[S]["AccName"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 18] = "Applicable";
                                                    GrdTrial[GrdTrial.Rows - 1, 19] = DtAccHead.Rows[k]["AccHead"].ToString();
                                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                }

                                            }
                                        }
                                    }
                                }
                            }
                            //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);


                        }
                    }
                }*/
                //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);


            }








            // }



            // }
        }

  
    

        private void BtnExprt_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {


                    GrdTrial.set_ColHidden(0, false);
                    GrdTrial.set_ColHidden(1, false);
                    GrdTrial.set_ColHidden(2, false);
                    GrdTrial.set_ColHidden(0, false);
                    GrdTrial.set_ColHidden(18, true);
                    GrdTrial.set_ColHidden(19, true);
                    GrdTrial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                    GrdTrial.set_ColHidden(0, true);
                    GrdTrial.set_ColHidden(1, true);
                    GrdTrial.set_ColHidden(2, true);
                    GrdTrial.set_ColHidden(18, true);
                    GrdTrial.set_ColHidden(19, true);
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show("Please give the another name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void BtnImport_Click(object sender, EventArgs e)
        {
            double TotalCount = 0;
            try
            {

                if (SW.ValidateForm(this))
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (String.IsNullOrEmpty(txtFilePath.Text) == false)
                        {
                            GrdTrial.Rows = 1;
                            GrdTrial.Cols = 20;
                            if (DTCheckForDuplicates(xlsDt, "ACCOUNT CODE", "Applicable") == true)
                            {
                                MessageBox.Show("Excel Sheet Data's  are duplicated", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                return;
                            }
                            else
                            {
                                Process1("");
                                for (int i = 1; i < GrdTrial.Rows; i++)
                                {
                                    if (Convert.ToString(GrdTrial[i, 3]) != "")
                                    {
                                        //if (Convert.ToString(GrdTrial[i, 18]) == "Applicable")
                                        //{
                                            if (xlsDt.Rows.Count > 0)
                                            {
                                                var Results1 = from row in xlsDt.AsEnumerable()
                                                               where ((row.Field<string>("Account Code") == Convert.ToString(GrdTrial[i, 3])) )
                                                               select row;


                                                DataTable Found = new DataTable();
                                                Found.Rows.Clear();
                                                if (Results1.Any())
                                                {
                                                    Found = Results1.CopyToDataTable();
                                                }
                                                if (Found.Rows.Count > 0)
                                                {
                                                    TotalCount = TotalCount + 1;
                                                    for (int m = 0; m < Found.Rows.Count; m++)
                                                    {
                                                        for (int k = 5; k <= 16; k++)
                                                        {
                                                            string MonName = Convert.ToString(GrdTrial[0, k]);
                                                            if (Found.Rows[m][MonName] != null)
                                                            {
                                                                if (Found.Rows[m][MonName].ToString() != "")
                                                                {
                                                                   // if()
                                                                    if (IsNumeric(Found.Rows[m][MonName]) == true)
                                                                    {
                                                                        GrdTrial[i, k] = Convert.ToDouble(Found.Rows[m][MonName]);

                                                                    }
                                                                    else
                                                                    {
                                                                         GrdTrial[i, k]="0.00"; 
                                                                    }
                                                                   
                                                                }
                                                                else
                                                                {
                                                                    GrdTrial[i, k] = "0.00";
                                                                }
                                                            }
                                                            else
                                                            {
                                                                GrdTrial[i, k] = "0.00";
                                                            }




                                                        }
                                                    }
                                                }
                                                //else
                                                //{
                                                //    GrdTrial.Rows = 1;
                                                //    GrdTrial.Cols = 20;
                                                //    MessageBox.Show("Please Check the Excel Location,Cost Center,Acc Code", SW.strCompanyName);
                                                //    return;
                                                //}

                                            }
                                        //}
                                    }
                                }
                                Gettotal();

                            }
                            if (TotalCount == 0)
                            {
                                GrdTrial.Rows = 1;
                                GrdTrial.Cols = 20;
                                MessageBox.Show("Please Check the Excel,Give the Correct Data", SW.strCompanyName);
                                return;
                            }

                        }
                        else
                        {
                            MessageBox.Show("File path should not be empty", "Budget Proposal", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public static bool IsNumeric(object Expression)
        {
            double retNum;

            bool isNum = Double.TryParse(Convert.ToString(Expression), System.Globalization.NumberStyles.Any, System.Globalization.NumberFormatInfo.InvariantInfo, out retNum);
            return isNum;
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    // lpclear();
                    if (MdlAuto.Budget == 1)
                    {
                        if (CmbProposalyear.Text == "")
                        {
                            MessageBox.Show("Proposal Year Should not be Empty", SW.strCompanyName);
                            CmbProposalyear.Focus();
                            return;
                        }
                    }

                    OpenFileDialog dlg = new OpenFileDialog();
                    dlg.DefaultExt = "xls";
                    dlg.FileName = "*.xls";
                    dlg.Filter = "Excel (*.xls)|*.xls";
                    if (dlg.ShowDialog() == DialogResult.OK)
                    {
                        txtFilePath.Text = dlg.FileName;
                        xlsDt = DTFromExcelFile(dlg.FileName);
                        if (xlsDt == null)
                        {
                            txtFilePath.Clear();
                            return;
                        }

                        if (MdlAuto.Budget == 0)
                        {
                            if (xlsDt.Columns[0].ColumnName.Trim().ToUpper() != "LOCATION" ||
                              xlsDt.Columns[1].ColumnName.Trim().ToUpper() != "MAIN CATEGORY" ||
                              xlsDt.Columns[2].ColumnName.Trim().ToUpper() != "COST CENTER" ||
                              xlsDt.Columns[3].ColumnName.Trim().ToUpper() != "ACCOUNT CODE" ||
                              xlsDt.Columns[4].ColumnName.Trim().ToUpper() != "ACCOUNT NAME" ||
                              xlsDt.Columns[5].ColumnName.Trim().ToUpper() != "APR-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[6].ColumnName.Trim().ToUpper() != "MAY-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[7].ColumnName.Trim().ToUpper() != "JUN-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[8].ColumnName.Trim().ToUpper() != "JUL-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[9].ColumnName.Trim().ToUpper() != "AUG-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[10].ColumnName.Trim().ToUpper() != "SEP-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[11].ColumnName.Trim().ToUpper() != "OCT-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[12].ColumnName.Trim().ToUpper() != "NOV-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[13].ColumnName.Trim().ToUpper() != "DEC-'" + MdlAuto.StrAccYear.Substring(2, 2) + "'" ||
                              xlsDt.Columns[14].ColumnName.Trim().ToUpper() != "JAN-'" + MdlAuto.StrAccYear.Substring(7, 2) + "'" ||
                              xlsDt.Columns[15].ColumnName.Trim().ToUpper() != "FEB-'" + MdlAuto.StrAccYear.Substring(7, 2) + "'" ||
                              xlsDt.Columns[16].ColumnName.Trim().ToUpper() != "MAR-'" + MdlAuto.StrAccYear.Substring(7, 2) + "'" ||
                              xlsDt.Columns[17].ColumnName.Trim().ToUpper() != "PROPOSED AMOUNT" ||
                              xlsDt.Columns[18].ColumnName.Trim().ToUpper() != "APPLICABLE")
                            {
                                MessageBox.Show("Excel Sheet is Invalid Format,Please check columns", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                txtFilePath.Clear();
                                return;
                            }
                        }
                        else if (MdlAuto.Budget == 1)
                        {
                            if (xlsDt.Columns[0].ColumnName.Trim().ToUpper() != "LOCATION" ||
                              xlsDt.Columns[1].ColumnName.Trim().ToUpper() != "MAIN CATEGORY" ||
                              xlsDt.Columns[2].ColumnName.Trim().ToUpper() != "COST CENTER" ||
                              xlsDt.Columns[3].ColumnName.Trim().ToUpper() != "ACCOUNT CODE" ||
                              xlsDt.Columns[4].ColumnName.Trim().ToUpper() != "ACCOUNT NAME" ||
                              xlsDt.Columns[5].ColumnName.Trim().ToUpper() != "JAN-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[6].ColumnName.Trim().ToUpper() != "FEB-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[7].ColumnName.Trim().ToUpper() != "MAR-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[8].ColumnName.Trim().ToUpper() != "APR-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[9].ColumnName.Trim().ToUpper() != "MAY-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[10].ColumnName.Trim().ToUpper() != "JUN-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[11].ColumnName.Trim().ToUpper() != "JUL-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[12].ColumnName.Trim().ToUpper() != "AUG-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[13].ColumnName.Trim().ToUpper() != "SEP-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[14].ColumnName.Trim().ToUpper() != "OCT-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[15].ColumnName.Trim().ToUpper() != "NOV-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||
                              xlsDt.Columns[16].ColumnName.Trim().ToUpper() != "DEC-'" + CmbProposalyear.Text.Substring(2, 2) + "'" ||

                              xlsDt.Columns[17].ColumnName.Trim().ToUpper() != "PROPOSED AMOUNT" ||
                              xlsDt.Columns[18].ColumnName.Trim().ToUpper() != "APPLICABLE")
                            {
                                MessageBox.Show("Excel Sheet is Invalid Format,Please check columns", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                txtFilePath.Clear();
                                return;
                            }
                        }

                        //if (xlsDt.Rows.Count > 1)
                        //{
                        //    xlsDt = DTRemoveRowsWithAllColumnsNullorEmpty(xlsDt);
                        //    if (xlsDt == null)
                        //    {

                        //        MessageBox.Show("Excel Sheet Contain no data", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //       // lpclear();
                        //        txtFilePath.Clear();
                        //        return;
                        //    }
                        //    //if (NoDataInExcel == true)
                        //    //{
                        //    //    MessageBox.Show("Excel Sheet Contain no data", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //    //    txtFilePath.Clear();
                        //    //    return;
                        //    //}
                        //}
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show("Please Check the Excel Columns", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtFilePath.Clear();
                return;


                // MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public static DataTable DTFromExcelFile(string excelPath)
        {
            System.Data.DataTable Schemadt = null;
            string sheetName = "";

            try
            {
                OleDbConnection oledbConn = new OleDbConnection();
                if (Path.GetExtension(excelPath) == ".xls")
                {
                    //oledbConn = new OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + excelPath + ";Extended Properties=\"Excel 12.0;HDR=No;IMEX=2\"");

                   // oledbConn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.4.0;Data Source=" + excelPath + ";" + "Extended Properties='Excel 8.0 Xml;HDR=YES;IMEX=1;';");
                    oledbConn = new System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OleDb.4.0; Data Source = " + excelPath + "; Extended Properties = \"Excel 8.0;HDR=Yes;IMEX=1\";");
                }
                else if (Path.GetExtension(excelPath) == ".xlsx")
                {
                    oledbConn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + excelPath + ";Extended Properties='Excel 8.0;HDR=YES;IMEX=1;';");
                }
                //
                oledbConn.Open();
                /**/
                Schemadt = oledbConn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                if (Schemadt == null)
                {
                    return null;
                }
                sheetName = Schemadt.Rows[0]["TABLE_NAME"].ToString();
                /**/
                OleDbCommand cmd = new OleDbCommand(); ;
                OleDbDataAdapter oleda = new OleDbDataAdapter();
                
               DataTable ds = new DataTable();
                cmd.Connection = oledbConn;
                cmd.CommandType = CommandType.Text;
                cmd.CommandText = "SELECT * FROM [" + sheetName + "]";
                oleda = new OleDbDataAdapter(cmd);
                oleda.Fill(ds);
                oledbConn.Close();
                return ds;
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("cannot open or write to the file"))
                {
                    MessageBox.Show("Excel Sheet is already Open", "", MessageBoxButtons.OK, MessageBoxIcon.Information);

                }

                return null;
            }
        }
        public static DataTable DTRemoveRowsWithAllColumnsNullorEmpty(DataTable dt)
        {
            try
            {
                NoDataInExcel = false;
                return dt.Rows.Cast<DataRow>().Where(row => !row.ItemArray.All(field => field is System.DBNull || string.Compare((field as string).Trim(), string.Empty) == 0)).CopyToDataTable();

            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("The source contains no DataRows"))
                {
                    //MessageBox.Show("Excel Sheet Contain no data", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    NoDataInExcel = true;

                }
                return null;
            }
        }
        public static bool DTCheckForDuplicates(DataTable dt, string column1, string column2)
        {

            try
            {

                var dups = from row in dt.Copy().AsEnumerable()
                           where ((row.Field<string>(column2) == Convert.ToString(column2)) && (row.Field<string>(column1) != "") && (row.Field<string>(column1) !=null))
                           group row by new { SubsystemTypeId = row.Field<string>(column1) }
                               into grp
                               where grp.Count() > 1
                               select grp.Key;

                if (dups.Any())
                {
                   // MessageBox.Show("The Follwing Acc Codes are Duplicated" + dups.ToArray());
                    return true;


                }
                else
                {
                    return false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.StackTrace.ToString(), ex.Message, MessageBoxButtons.OK);
                return true;
            }


        }

        private void TxtlocationCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdTrial.Rows = 1;
                GrdTrial.Cols = 20;
                TxtCostcenterCode.Clear();
                TxtCostcenterName.Clear();
                TxtmaincategoryCode.Clear();
                TxtmaincategoryName.Clear();
                txtFilePath.Clear();
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtlocationCode.Clear();
            Txtlocationname.Clear();
            TxtCostcenterCode.Clear();
            TxtCostcenterName.Clear();
            TxtmaincategoryCode.Clear();
            TxtmaincategoryName.Clear();
            txtFilePath.Clear();
        }

        private void CmbProposalyear_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdTrial.Rows = 1;
        }
    }
}
