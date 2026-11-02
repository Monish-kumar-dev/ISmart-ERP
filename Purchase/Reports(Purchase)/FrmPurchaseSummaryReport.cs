using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPurchaseSummaryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();


        public FrmPurchaseSummaryReport()
        {
            InitializeComponent();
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
        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPurchaseSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmPurchaseSummaryReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {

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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            TxtSCCode.Clear();
            TxtSCName.Clear();
            TxtServiceCode.Clear();
            TxtServiceName.Clear();
            TxtGradeCode.Clear();
            TxtGradeName.Clear();
            TxtSubGroupCode.Clear();
            TxtSubGroupName.Clear();
            TxtPartCode.Clear();
            TxtPartName.Clear();
            TxtmainItemCode.Clear();
            TxtMainItemName.Clear();
            TxtGradeName.Clear();
            TxtStandardCode.Clear();
            TxtSupplierCode.Clear();
            TxtSupplierName.Clear();
            txtEntryNo.Clear();
            TxtEntryDate.Clear();
            TxtOperationCode.Clear();
            TxtOpName.Clear();
            CmbPurchaseSummary.SelectedIndex = -1;
            GrdPurchaseSummary.Rows.Count = 1;
            txtEntryNo.Visible = false;
            TxtEntryDate.Visible = false;
            label23.Visible = false;
            TxtStandardCode.Visible = false;
            TxtStandardName.Visible = false;
            label19.Visible = false;
            TxtGradeCode.Visible = false;
            TxtGradeName.Visible = false;
            label17.Visible = false;
            TxtmainItemCode.Visible = false;
            TxtMainItemName.Visible = false;
            label15.Visible = false;
            TxtServiceCode.Visible = false;
            TxtServiceName.Visible = false;
            label13.Visible = false;
            TxtSCCode.Visible = false;
            TxtSCName.Visible = false;
            label11.Visible = false;
            TxtPartCode.Visible = false;
            TxtPartName.Visible = false;
            label9.Visible = false;
            TxtItemCode.Visible = false;
            TxtItemName.Visible = false;
            label7.Visible = false;
            TxtSubGroupCode.Visible = false;
            TxtSubGroupName.Visible = false;
            label1.Visible = false;
            TxtMainGroupCode.Visible = false;
            TxtMainGroupName.Visible = false;
            label2.Visible = false;
            TxtSupplierCode.Visible = false;
            TxtSupplierName.Visible = false;
            label21.Visible = false;

            

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbPurchaseSummary.Text != "")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            } 
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MainGroup":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Main Group Master")
                            {
                                string str = "select distinct MainGroupCode,MainGroupName from Tbl_MainGroup";
                                SW.SWComSearch(str, "MainGroup", "MainGroupCode", "MainGroupName", this, "", "MainGroup Code", "MainGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbPurchaseSummary.Text == "Sub Group Master")
                            {
                                string str = "select distinct a.MainGroupCode,b.MainGroupName from Tbl_ItemSubGroup a,Tbl_MainGroup b where a.MainGroupCode=b.MainGroupCode ";
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SubGroupCode=" + "'" + TxtSubGroupCode.Text + "'";
                                }

                                SW.SWComSearch(str, "MainGroup", "a.MainGroupCode", "b.MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == false)
                            {
                                string str = "select distinct a.MainGroup,b.MainGroupName from Tbl_ItemHd a,Tbl_MainGroup  b where a.MainGroup=b.MainGroupCode";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == true)
                            {
                                string str = "select distinct a.MainGroup,b.MainGroupName from Tbl_ItemHd a,Tbl_MainGroup  b where a.MainGroup=b.MainGroupCode and a.inactivate=1";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                        }

                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "SubGroup":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Sub Group Master")
                            {
                                string str = "select distinct a.SubGroupCode,a.SubGroupName from Tbl_ItemSubGroup a,Tbl_MainGroup b where a.MainGroupCode=b.MainGroupCode ";
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroupCode=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "SubGroup", "SubGroupCode", "SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == false)
                            {
                                string str = "select distinct a.SubGroup,b.SubGroupName from Tbl_ItemHd a,Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode ";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == true)
                            {
                                string str = "select distinct a.SubGroup,b.SubGroupName from Tbl_ItemHd a,Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode and a.inactivate=1";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "SubGroup", "a.SubGroup", "b.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                            }
                            if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
                            {
                                string str = "select distinct a.SubGroupCode,b.SubGroupName from Tbl_SupMat a,Tbl_ItemSubGroup b,Tbl_ItemHd c where a.SubGroupCode=b.SubGroupCode and a.ItemCode=c.ItemCode";
                                if (TxtSupplierCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SupplierCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                SW.SWComSearch(str, "SubGroup", "a.SubGroupCode", "b.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }

                        break;

                    case "Item":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {

                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == false)
                            {
                                string str = "select distinct a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ItemHd a,Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode ";
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == true)
                            {
                                string str = "select distinct a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ItemHd a,Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode  and a.inactivate=1 ";
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SubGroup=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                if (TxtMainGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MainGroup=" + "'" + TxtMainGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
                            {
                                string str = "select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_SupMat a,Tbl_VendorHd b,Tbl_ItemHd c where a.SupplierCode=b.PartyCode and a.ItemCode=c.ItemCode";
                                if (TxtSupplierCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SupplierCode=" + "'" + TxtSupplierCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SubGroupCode=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbPurchaseSummary.Text == "SubContractor Mapping")
                            {
                                string str = "select distinct ProductCode,ProductName,b.CustomerPartNo from Tbl_SubOpMap a inner join tbl_itemhd b on a.ProductCode=b.ItemCode where 1=1 ";

                                if (TxtSCCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "SubContractCode=" + "'" + TxtSCCode.Text + "'";
                                }
                                if (TxtOperationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "OperationCode=" + "'" + TxtOperationCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Item", "ProductCode", "ProductName", this, "where", "Product Code", "Product Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Vendor":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Vendor Master")
                            {
                                string str = "select distinct PartyCode,PartyName from Tbl_VendorHd";
                                SW.SWComSearch(str, "Vendor", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else
                            {
                                MessageBox.Show("Please select  type");
                                return;
                            }
                        }
                        break;

                    case "Supplier":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
                            {
                                string str = "select distinct a.SupplierCode,b.PartyName from Tbl_SupMat a,Tbl_VendorHd b,Tbl_ItemHd c where a.SupplierCode=b.PartyCode and a.ItemCode=c.ItemCode ";
                                SW.SWComSearch(str, "Supplier", "a.SupplierCode", "b.PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
                            {
                                string str = "select distinct a.SupplierCode,b.PartyName from Tbl_SupMat a,Tbl_VendorHd b,Tbl_ItemHd c where a.SupplierCode=b.PartyCode and a.ItemCode=c.ItemCode";
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.SubGroupCode=" + "'" + TxtSubGroupCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Supplier", "a.SupplierCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "SubContractorMapping":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "SubContractor Mapping")
                            {
                                string str = "select distinct SubContractCode,SubContractName from Tbl_SubOpMap where 1=1 ";
                                if (TxtOperationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "OperationCode=" + "'" + TxtOperationCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ProductCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                SW.SWComSearch(str, "SubContractorMapping", "SubContractCode", "SubContractName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "Operation":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "SubContractor Mapping")
                            {
                                string str = "select distinct OperationCode,OperationName from Tbl_SubOpMap where 1=1 ";
                                if (TxtSCCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "SubContractCode=" + "'" + TxtSCCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ProductCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Operation", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "Service":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Service Master")
                            {
                                string str = "select distinct ServiceCode,ServiceName from Tbl_Service";
                                SW.SWComSearch(str, "Service", "ServiceCode", "ServiceName", this, "", "Service Code", "Service Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "ItemConversion":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Item Conversion")
                            {
                                string str = "select distinct MainItemCode,MainItemUom from Tbl_ItemConversionMap";
                                SW.SWComSearch(str, "ItemConversion", "MainItemCode", "MainItemUom", this, "", "Main ItemCode", "MainItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Grade":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Grade Master")
                            {
                                string str = "select distinct a.GradeCode,a.GradeName from Tbl_GradeMaster A,Tbl_StandardMaster B where a.StandardCode = b.StandardCode ";
                                if (TxtStandardCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.StandardCode=" + "'" + TxtStandardCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Grade", "a.GradeCode", "a.GradeName", this, "where", "Grade Code", "Grade Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                           
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Standard":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Grade Master")
                            {
                                string str = "select distinct a.StandardCode,a.StandardName from Tbl_StandardMaster A ,Tbl_GradeMaster B where a.StandardCode = b.StandardCode  ";
                                if (TxtGradeCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GradeCode=" + "'" + TxtGradeCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Standard", "a.StandardCode", "a.StandardName", this, "where", "Standard Code", "Standard Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbPurchaseSummary.Text == "Standard Master")
                            {
                                string str = "select distinct a.StandardCode,a.StandardName from Tbl_StandardMaster A where 1=1 ";
                                SW.SWComSearch(str, "Standard", "a.StandardCode", "a.StandardName", this, "where", "Standard Code", "Standard Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;

                    case "TermsAndCondition":
                        if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
                        {
                            if (CmbPurchaseSummary.Text == "Terms And Condition")
                            {
                                string str = "select distinct EntryNo,EntryDate from Tbl_TermsCondition";
                                SW.SWComSearch(str, "TermsAndCondition", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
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
                    case "MainGroup":
                        TxtMainGroupCode.Text = FrmView.listvar;
                        TxtMainGroupName.Text = FrmView.ListSubVar;
                        break;
                    case "SubGroup":
                        TxtSubGroupCode.Text = FrmView.listvar;
                        TxtSubGroupName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Supplier":
                        TxtSupplierCode.Text = FrmView.listvar;
                        TxtSupplierName.Text = FrmView.ListSubVar;
                        break;

                    case "SubContractorMapping":
                        TxtSCCode.Text = FrmView.listvar;
                        TxtSCName.Text = FrmView.ListSubVar;
                        break;

                    case "Service":
                        TxtServiceCode.Text = FrmView.listvar;
                        TxtServiceName.Text = FrmView.ListSubVar;
                        break;


                    case "ItemConversion":
                        TxtmainItemCode.Text = FrmView.listvar;
                        TxtMainItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Grade":
                        TxtGradeCode.Text = FrmView.listvar;
                        TxtGradeName.Text = FrmView.ListSubVar;
                        break;

                    case "Vendor":
                        TxtPartCode.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;

                   
                    case "Standard":
                        TxtStandardCode.Text = FrmView.listvar;
                        TxtStandardName.Text = FrmView.ListSubVar;
                        break;

                    case "TermsAndCondition":
                        txtEntryNo.Text = FrmView.listvar;
                        TxtEntryDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "Operation":
                        TxtOperationCode.Text = FrmView.listvar;
                        TxtOpName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport()
        {
            if (CmbPurchaseSummary.Text != "" && CmbPurchaseSummary.Text != null)
            {
                if (CmbPurchaseSummary.Text == "Main Group Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 5;
                    GrdPurchaseSummary[0, 1] = "MainGroup Code";
                    GrdPurchaseSummary[0, 2] = "MainGroup Name";
                    GrdPurchaseSummary[0, 3] = "UserID";
                    GrdPurchaseSummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt(TxtMainGroupCode.Text, "", "", "", "", "", "", "", "", "", "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["MainGroupCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["MainGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["EntryDate"].ToString();
                          
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }

                }

                else if (CmbPurchaseSummary.Text == "Sub Group Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 7;
                    GrdPurchaseSummary[0, 1] = "SubGroup Code";
                    GrdPurchaseSummary[0, 2] = "SubGroup Name";
                    GrdPurchaseSummary[0, 3] = "MainGroup Code";
                    GrdPurchaseSummary[0, 4] = "MainGroup Name";
                    GrdPurchaseSummary[0, 5] = "UserID";
                    GrdPurchaseSummary[0, 6] = "Entry Date";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt(TxtMainGroupCode.Text, TxtSubGroupCode.Text, "", "", "", "", "", "", "", "", "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["SubGroupCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["SubGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["MainGroupCode"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["MainGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["EntryDate"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == false)
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 31;
                    GrdPurchaseSummary[0, 1] = "Main Group Code";
                    GrdPurchaseSummary[0, 2] = "Main Group Name";
                    GrdPurchaseSummary[0, 3] = "Sub Group Code";
                    GrdPurchaseSummary[0, 4] = "Sub Group Name";
                    GrdPurchaseSummary[0, 5] = "Item Code";
                    GrdPurchaseSummary[0, 6] = "Item Name";
                    GrdPurchaseSummary[0, 7] = "Customer PartNo";
                    GrdPurchaseSummary[0, 8] = "UOM";
                    GrdPurchaseSummary[0, 9] = "Cost";
                    GrdPurchaseSummary[0, 10] = "Minimum Stock Qty";
                    GrdPurchaseSummary[0, 11] = "Max Stock Qty";
                    GrdPurchaseSummary[0, 12] = "Item Type";
                    GrdPurchaseSummary[0, 13] = "Standard";
                    GrdPurchaseSummary[0, 14] = "Grade";
                    GrdPurchaseSummary[0, 15] = "Valuation";
                    GrdPurchaseSummary[0, 16] = "HSN No";
                    GrdPurchaseSummary[0, 17] = "Item Shape";
                    GrdPurchaseSummary[0, 18] = "Weight Qty";
                    GrdPurchaseSummary[0, 19] = "Length";
                    GrdPurchaseSummary[0, 20] = "Thickness";
                    GrdPurchaseSummary[0, 21] = "MinOrderQty";
                    GrdPurchaseSummary[0, 22] = "Density";
                    GrdPurchaseSummary[0, 23] = "Category";
                    GrdPurchaseSummary[0, 24] = "Mould Items";
                    GrdPurchaseSummary[0, 25] = "Serial No Applicable";
                    GrdPurchaseSummary[0, 26] = "Heat No Required";
                    GrdPurchaseSummary[0, 27] = "Commodity Name";
                    GrdPurchaseSummary[0, 28] = "Sales Classification";
                    GrdPurchaseSummary[0, 29] = "Entry Date";
                    //GrdPurchaseSummary[0, 30] = "Tax Code";
                    //GrdPurchaseSummary[0, 31] = "Tax Percentage";
                    GrdPurchaseSummary[0, 30] = "Make";

                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt(TxtMainGroupCode.Text, TxtSubGroupCode.Text, TxtItemCode.Text, "", "", "", "", "", "", "", "", CmbPurchaseSummary.Text, "");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["MainGroup"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["MainGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["SubGroup"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["SubGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["UOM"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["Cost"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["MinStockQty"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["MaxStockQty"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["ItemType"].ToString();
                            GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["Standard"].ToString();
                            GrdPurchaseSummary[i + 1, 14] = DtDatas.Rows[i]["Grade"].ToString();
                            GrdPurchaseSummary[i + 1, 15] = DtDatas.Rows[i]["Valuation"].ToString();
                            GrdPurchaseSummary[i + 1, 16] = DtDatas.Rows[i]["TariffNo"].ToString();
                            GrdPurchaseSummary[i + 1, 17] = DtDatas.Rows[i]["ItemShape"].ToString();
                            GrdPurchaseSummary[i + 1, 18] = DtDatas.Rows[i]["WeightQty"].ToString();
                            GrdPurchaseSummary[i + 1, 19] = DtDatas.Rows[i]["Length"].ToString();
                            GrdPurchaseSummary[i + 1, 20] = DtDatas.Rows[i]["Thickness"].ToString();
                            GrdPurchaseSummary[i + 1, 21] = DtDatas.Rows[i]["MinOrderQty"].ToString();
                            GrdPurchaseSummary[i + 1, 22] = DtDatas.Rows[i]["Density"].ToString();
                            GrdPurchaseSummary[i + 1, 23] = DtDatas.Rows[i]["Category"].ToString();
                            GrdPurchaseSummary[i + 1, 24] = DtDatas.Rows[i]["MouldItems"].ToString();
                            GrdPurchaseSummary[i + 1, 25] = DtDatas.Rows[i]["SerialNoApplicable"].ToString();
                            GrdPurchaseSummary[i + 1, 26] = DtDatas.Rows[i]["LotNoRequired"].ToString();
                            GrdPurchaseSummary[i + 1, 27] = DtDatas.Rows[i]["CommodityName"].ToString();
                            GrdPurchaseSummary[i + 1, 28] = DtDatas.Rows[i]["Classification"].ToString();
                            GrdPurchaseSummary[i + 1, 29] = DtDatas.Rows[i]["EntryDate"].ToString();
                            // GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Taxcode"].ToString();
                            //  GrdPurchaseSummary[i + 1, 31] = DtDatas.Rows[i]["percentage"].ToString();

                            GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Make"].ToString();



                            GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Make"].ToString();

                        }


                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Item Master" && checkBox1.Checked == true)
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 31;
                    GrdPurchaseSummary[0, 1] = "Main Group Code";
                    GrdPurchaseSummary[0, 2] = "Main Group Name";
                    GrdPurchaseSummary[0, 3] = "Sub Group Code";
                    GrdPurchaseSummary[0, 4] = "Sub Group Name";
                    GrdPurchaseSummary[0, 5] = "Item Code";
                    GrdPurchaseSummary[0, 6] = "Item Name";
                    GrdPurchaseSummary[0, 7] = "Customer PartNo";
                    GrdPurchaseSummary[0, 8] = "UOM";
                    GrdPurchaseSummary[0, 9] = "Cost";
                    GrdPurchaseSummary[0, 10] = "Minimum Stock Qty";
                    GrdPurchaseSummary[0, 11] = "Max Stock Qty";
                    GrdPurchaseSummary[0, 12] = "Item Type";
                    GrdPurchaseSummary[0, 13] = "Standard";
                    GrdPurchaseSummary[0, 14] = "Grade";
                    GrdPurchaseSummary[0, 15] = "Valuation";
                    GrdPurchaseSummary[0, 16] = "HSN No";
                    GrdPurchaseSummary[0, 17] = "Item Shape";
                    GrdPurchaseSummary[0, 18] = "Weight Qty";
                    GrdPurchaseSummary[0, 19] = "Length";
                    GrdPurchaseSummary[0, 20] = "Thickness";
                    GrdPurchaseSummary[0, 21] = "MinOrderQty";
                    GrdPurchaseSummary[0, 22] = "Density";
                    GrdPurchaseSummary[0, 23] = "Category";
                    GrdPurchaseSummary[0, 24] = "Mould Items";
                    GrdPurchaseSummary[0, 25] = "Serial No Applicable";
                    GrdPurchaseSummary[0, 26] = "Heat No Required";
                    GrdPurchaseSummary[0, 27] = "Commodity Name";
                    GrdPurchaseSummary[0, 28] = "Sales Classification";
                    GrdPurchaseSummary[0, 29] = "Entry Date";
                    //GrdPurchaseSummary[0, 30] = "Tax Code";
                    //GrdPurchaseSummary[0, 31] = "Tax Percentage";
                    GrdPurchaseSummary[0, 30] = "Make";

                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt(TxtMainGroupCode.Text, TxtSubGroupCode.Text, TxtItemCode.Text, "", "", "", "", "", "", "", "", "Inactivate", "");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["MainGroup"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["MainGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["SubGroup"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["SubGroupName"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["UOM"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["Cost"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["MinStockQty"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["MaxStockQty"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["ItemType"].ToString();
                            GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["Standard"].ToString();
                            GrdPurchaseSummary[i + 1, 14] = DtDatas.Rows[i]["Grade"].ToString();
                            GrdPurchaseSummary[i + 1, 15] = DtDatas.Rows[i]["Valuation"].ToString();
                            GrdPurchaseSummary[i + 1, 16] = DtDatas.Rows[i]["TariffNo"].ToString();
                            GrdPurchaseSummary[i + 1, 17] = DtDatas.Rows[i]["ItemShape"].ToString();
                            GrdPurchaseSummary[i + 1, 18] = DtDatas.Rows[i]["WeightQty"].ToString();
                            GrdPurchaseSummary[i + 1, 19] = DtDatas.Rows[i]["Length"].ToString();
                            GrdPurchaseSummary[i + 1, 20] = DtDatas.Rows[i]["Thickness"].ToString();
                            GrdPurchaseSummary[i + 1, 21] = DtDatas.Rows[i]["MinOrderQty"].ToString();
                            GrdPurchaseSummary[i + 1, 22] = DtDatas.Rows[i]["Density"].ToString();
                            GrdPurchaseSummary[i + 1, 23] = DtDatas.Rows[i]["Category"].ToString();
                            GrdPurchaseSummary[i + 1, 24] = DtDatas.Rows[i]["MouldItems"].ToString();
                            GrdPurchaseSummary[i + 1, 25] = DtDatas.Rows[i]["SerialNoApplicable"].ToString();
                            GrdPurchaseSummary[i + 1, 26] = DtDatas.Rows[i]["LotNoRequired"].ToString();
                            GrdPurchaseSummary[i + 1, 27] = DtDatas.Rows[i]["CommodityName"].ToString();
                            GrdPurchaseSummary[i + 1, 28] = DtDatas.Rows[i]["Classification"].ToString();
                            GrdPurchaseSummary[i + 1, 29] = DtDatas.Rows[i]["EntryDate"].ToString();
                            // GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Taxcode"].ToString();
                            //  GrdPurchaseSummary[i + 1, 31] = DtDatas.Rows[i]["percentage"].ToString();

                            GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Make"].ToString();



                            GrdPurchaseSummary[i + 1, 30] = DtDatas.Rows[i]["Make"].ToString();

                        }


                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }


                else if (CmbPurchaseSummary.Text == "Vendor Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 24;
                    GrdPurchaseSummary[0, 1] = "Party Code";
                    GrdPurchaseSummary[0, 2] = "Party Name";
                    GrdPurchaseSummary[0, 3] = "Office Address1";
                    GrdPurchaseSummary[0, 4] = "Office Address2";
                    GrdPurchaseSummary[0, 5] = "City";
                    GrdPurchaseSummary[0, 6] = "Type Concern";
                    GrdPurchaseSummary[0, 7] = "Party Type";
                    GrdPurchaseSummary[0, 8] = "Bank Name";
                    GrdPurchaseSummary[0, 9] = "Account No";
                    GrdPurchaseSummary[0, 10] = "Account";
                    GrdPurchaseSummary[0, 11] = "Branch Bank";
                    GrdPurchaseSummary[0, 12] = "City Bank";
                    GrdPurchaseSummary[0, 13] = "Email";
                    GrdPurchaseSummary[0, 14] = "Cst No";
                    GrdPurchaseSummary[0, 15] = "Pan No";
                    GrdPurchaseSummary[0, 16] = "Ecc No";
                    GrdPurchaseSummary[0, 17] = "TIN No";
                    GrdPurchaseSummary[0, 18] = "Mobile No";
                    GrdPurchaseSummary[0, 19] = "Area Code";
                    GrdPurchaseSummary[0, 20] = "Service TaxNo";
                    GrdPurchaseSummary[0, 21] = "Manufacture";
                    GrdPurchaseSummary[0, 22] = "GST No";
                    GrdPurchaseSummary[0, 23] = "Vendor Code";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    DtDatas = BL.SelectPurchaseSummaryRpt("","","",TxtPartCode.Text,"","","","","","","",CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["PartyCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["PartyName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["OfficeAddress1"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["OfficeAddress2"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["City"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["TypeConcern"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["PartyType"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["BankName"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["AccountNo"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["Account"].ToString();
                            GrdPurchaseSummary[i + 1, 11] = DtDatas.Rows[i]["BranchBank"].ToString();
                            GrdPurchaseSummary[i + 1, 12] = DtDatas.Rows[i]["CityBank"].ToString();
                            GrdPurchaseSummary[i + 1, 13] = DtDatas.Rows[i]["Email"].ToString();
                            GrdPurchaseSummary[i + 1, 14] = DtDatas.Rows[i]["CstNo"].ToString();
                            GrdPurchaseSummary[i + 1, 15] = DtDatas.Rows[i]["PanNo"].ToString();
                            GrdPurchaseSummary[i + 1, 16] = DtDatas.Rows[i]["EccNo"].ToString();
                            GrdPurchaseSummary[i + 1, 17] = DtDatas.Rows[i]["TINNo"].ToString();
                            GrdPurchaseSummary[i + 1, 18] = DtDatas.Rows[i]["MobileNo"].ToString();
                            GrdPurchaseSummary[i + 1, 19] = DtDatas.Rows[i]["AreaCode"].ToString();
                            GrdPurchaseSummary[i + 1, 20] = DtDatas.Rows[i]["ServiceTaxNo"].ToString();
                            GrdPurchaseSummary[i + 1, 21] = DtDatas.Rows[i]["Manufacture"].ToString();
                            GrdPurchaseSummary[i + 1, 22] = DtDatas.Rows[i]["GstInNo"].ToString();
                            GrdPurchaseSummary[i + 1, 23] = DtDatas.Rows[i]["VendorCode"].ToString();


                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 10;
                    GrdPurchaseSummary[0, 1] = "Supplier Code";
                    GrdPurchaseSummary[0, 2] = "Supplier Name";
                    GrdPurchaseSummary[0, 3] = "Sub Group Code";
                    GrdPurchaseSummary[0, 4] = "Item Code";
                    GrdPurchaseSummary[0, 5] = "Customer PartNo";
                    GrdPurchaseSummary[0, 6] = "Item Name"; 
                    GrdPurchaseSummary[0, 7] = "Rate";
                    GrdPurchaseSummary[0, 8] = "UOM";
                    GrdPurchaseSummary[0, 9] = "Valid Till";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("",TxtSubGroupCode.Text, TxtItemCode.Text,"",TxtSupplierCode.Text,"","","","","","",CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["SupplierCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["SupplierName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["SubGroupCode"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["Rate"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["UOM"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["ValidTill"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "SubContractor Mapping")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 11;
                    GrdPurchaseSummary[0, 1] = "SubContract Code";
                    GrdPurchaseSummary[0, 2] = "SubContract Name";
                    GrdPurchaseSummary[0, 3] = "Product Code";
                    GrdPurchaseSummary[0, 4] = "Product Name";
                    GrdPurchaseSummary[0, 5] = "Customer Part No";
                    GrdPurchaseSummary[0, 6] = "Operation Code";
                    GrdPurchaseSummary[0, 7] = "Operation Name";
                    GrdPurchaseSummary[0, 8] = "Rate";
                    GrdPurchaseSummary[0, 9] = "EntryDate";
                    GrdPurchaseSummary[0, 10] = "UOM";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("", "",TxtItemCode.Text, "", "",TxtSCCode.Text,"", "","", "","", CmbPurchaseSummary.Text,TxtOperationCode.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["SubContractCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["SubContractName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["ProductCode"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["ProductName"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["OperationCode"].ToString();
                            GrdPurchaseSummary[i + 1, 7] = DtDatas.Rows[i]["OperationName"].ToString();
                            GrdPurchaseSummary[i + 1, 8] = DtDatas.Rows[i]["Rate"].ToString();
                            GrdPurchaseSummary[i + 1, 9] = DtDatas.Rows[i]["EntryDate"].ToString();
                            GrdPurchaseSummary[i + 1, 10] = DtDatas.Rows[i]["UOM"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }

                else if (CmbPurchaseSummary.Text == "Service Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 5;
                    GrdPurchaseSummary[0, 1] = "Service Code";
                    GrdPurchaseSummary[0, 2] = "Service Name";
                    GrdPurchaseSummary[0, 3] = "UserID";
                    GrdPurchaseSummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("", "", "", "", "", "", "", TxtServiceCode.Text, "", "", "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["ServiceCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["ServiceName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["EntryDate"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Item Conversion")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 5;
                    GrdPurchaseSummary[0, 1] = "Main Item Code";
                    GrdPurchaseSummary[0, 2] = "Main Item Uom";
                    GrdPurchaseSummary[0, 3] = "UOM";
                    GrdPurchaseSummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("", "", "", "", "", "", TxtmainItemCode.Text, "", "", "", "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["MainItemCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["MainItemUom"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["EntryDate"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Grade Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 7;
                    GrdPurchaseSummary[0, 1] = "Standard Code";
                    GrdPurchaseSummary[0, 2] = "Standard Name";
                    GrdPurchaseSummary[0, 3] = "Grade Code";
                    GrdPurchaseSummary[0, 4] = "Grade Name";
                    GrdPurchaseSummary[0, 5] = "UserId";
                    GrdPurchaseSummary[0, 6] = "Entry Date";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    DtDatas = BL.SelectPurchaseSummaryRpt("", "", "", "", "", "", "", "",TxtGradeCode.Text,TxtStandardCode.Text, "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["StandardCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["StandardName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["GradeCode"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["GradeName"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 6] = DtDatas.Rows[i]["EntryDate"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
                else if (CmbPurchaseSummary.Text == "Standard Master")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 6;
                    GrdPurchaseSummary[0, 1] = "Standard Code";
                    GrdPurchaseSummary[0, 2] = "Standard Name";
                    GrdPurchaseSummary[0, 3] = "UserId";
                    GrdPurchaseSummary[0, 4] = "Entry Date";
                    GrdPurchaseSummary[0, 5] = "Density";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("", "", "", "", "", "", "", "", "",TxtStandardCode.Text, "", CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["StandardCode"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["StandardName"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["EntryDate"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["Density"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }

                else if (CmbPurchaseSummary.Text == "Terms And Condition")
                {
                    GrdPurchaseSummary.Rows.Count = 1;
                    GrdPurchaseSummary.Cols.Count = 6 ;
                    GrdPurchaseSummary[0, 1] = "Entry No";
                    GrdPurchaseSummary[0, 2] = "Entry Date";
                    GrdPurchaseSummary[0, 3] = "Terms Type";
                    GrdPurchaseSummary[0, 4] = "Terms Condition";
                    GrdPurchaseSummary[0, 5] = "UserId";
                    CellStyle cs = GrdPurchaseSummary.Styles.Add("First");
                    cs.Font = new Font(GrdPurchaseSummary.Font, FontStyle.Bold);
                    GrdPurchaseSummary.Rows[0].Style = cs;
                    GrdPurchaseSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectPurchaseSummaryRpt("","","","","","","","","","",txtEntryNo.Text, CmbPurchaseSummary.Text,"");
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdPurchaseSummary.Rows.Add();
                            GrdPurchaseSummary[i + 1, 1] = DtDatas.Rows[i]["EntryNo"].ToString();
                            GrdPurchaseSummary[i + 1, 2] = DtDatas.Rows[i]["EntryDate"].ToString();
                            GrdPurchaseSummary[i + 1, 3] = DtDatas.Rows[i]["TermsType"].ToString();
                            GrdPurchaseSummary[i + 1, 4] = DtDatas.Rows[i]["TermsCondition"].ToString();
                            GrdPurchaseSummary[i + 1, 5] = DtDatas.Rows[i]["UserId"].ToString();

                        }
                        SW.SWRowHeaderNocomp(GrdPurchaseSummary);
                        GrdPurchaseSummary.AutoSizeCols();
                    }
                }
            }
        }

        private void TxtMainGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSCCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("SubContractorMapping");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SubContractorMapping");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubContractorMapping");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                    return;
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

        private void TxtServiceCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Service");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtServiceCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Service");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtServiceCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Service");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtGradeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Grade");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtGradeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Grade");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtGradeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Grade");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void txtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("TermsAndCondition");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void txtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("TermsAndCondition");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void txtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("TermsAndCondition");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtStandardCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Standard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtStandardCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Standard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtStandardCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Standard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtmainItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("ItemConversion");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtmainItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemConversion");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtmainItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemConversion");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Vendor");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSubGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SubGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSubGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSubGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void CmbPurchaseSummary_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdPurchaseSummary.Rows.Count = 0;
            GrdPurchaseSummary.Rows.Count = 1;
            GrdPurchaseSummary.Rows.Fixed = 1;
            TxtOpName.Clear();
            TxtOperationCode.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            txtEntryNo.Clear();
            TxtEntryDate.Clear();
            TxtPartCode.Clear();
            TxtPartName.Clear();
            TxtServiceCode.Clear();
            TxtServiceName.Clear();
            TxtGradeCode.Clear();
            TxtGradeName.Clear();
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            TxtStandardCode.Clear();
            TxtStandardName.Clear();
            TxtSupplierCode.Clear();
            TxtSupplierName.Clear();
            checkBox1.Visible = false;
            if (CmbPurchaseSummary.Text == "Main Group Master")
            {
                TxtMainGroupCode.Visible = true;
                TxtMainGroupName.Visible = true;
                label2.Visible = true;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                TxtMainGroupCode.Clear();
                TxtMainGroupName.Clear();
                checkBox1.Visible = false;

            }
            if (CmbPurchaseSummary.Text == "Sub Group Master")
            {
                TxtSubGroupCode.Visible = true;
                TxtSubGroupName.Visible = true;
                label1.Visible = true;
                TxtMainGroupCode.Visible = true;
                TxtMainGroupName.Visible = true;
                label2.Visible = true;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                TxtSubGroupCode.Clear();
                TxtSubGroupName.Clear();
                checkBox1.Visible = false;

            }
            if (CmbPurchaseSummary.Text == "Item Master")
            {
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label7.Visible = true;
                TxtSubGroupCode.Visible = true;
                TxtSubGroupName.Visible = true;
                label1.Visible = true;
                TxtMainGroupCode.Visible = true;
                TxtMainGroupName.Visible = true;
                label2.Visible = true;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtMainGroupCode.Clear();
                TxtMainGroupName.Clear();

                TxtSubGroupCode.Clear();
                TxtSubGroupName.Clear();
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = true;

            }

            if (CmbPurchaseSummary.Text == "Vendor Master")
            {
                TxtPartCode.Visible = true;
                TxtPartName.Visible = true;
                label9.Visible = true;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;


            }
            if (CmbPurchaseSummary.Text == "SubContractor Mapping")
            {
                TxtSCCode.Visible = true;
                TxtSCName.Visible = true;
                label11.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label7.Visible = true;
                TxtOperationCode.Visible = true;
                TxtOpName.Visible = true;
                label25.Visible = true;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = true;
                TxtOpName.Visible = true;
                label25.Visible = true;
                TxtOperationCode.Clear();
                TxtOpName.Clear();
                TxtSCCode.Clear();
                TxtSCName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                checkBox1.Visible = false;

            }

            if (CmbPurchaseSummary.Text == "Service Master")
            {
                TxtServiceCode.Visible = true;
                TxtServiceName.Visible = true;
                label13.Visible = true;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;


            }
            if (CmbPurchaseSummary.Text == "Item Conversion")
            {
                TxtmainItemCode.Visible = true;
                TxtMainItemName.Visible = true;
                label15.Visible = true;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;

            }

            if (CmbPurchaseSummary.Text == "Grade Master")
            {
                TxtGradeCode.Visible = true;
                TxtGradeName.Visible = true;
                label17.Visible = true;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;

                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtStandardCode.Visible = true;
                TxtStandardName.Visible = true;
                label19.Visible = true;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;


            }
            if (CmbPurchaseSummary.Text == "Standard Master")
            {

                TxtStandardCode.Visible = true;
                TxtStandardName.Visible = true;
                label19.Visible = true;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;


            }
            if (CmbPurchaseSummary.Text == "Vendor Item Mapping")
            {
                TxtSupplierCode.Visible = true;
                TxtSupplierName.Visible = true;
                label21.Visible = true;
                TxtSubGroupCode.Visible = true;
                TxtSubGroupName.Visible = true;
                label1.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label7.Visible = true;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                txtEntryNo.Visible = false;
                TxtEntryDate.Visible = false;
                label23.Visible = false;
                TxtSubGroupCode.Clear();
                TxtSubGroupName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtSupplierCode.Clear();
                TxtSupplierName.Clear();
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;


            }

            if (CmbPurchaseSummary.Text == "Terms And Condition")
            {
                txtEntryNo.Visible = true;
                TxtEntryDate.Visible = true;
                label23.Visible = true;
                TxtStandardCode.Visible = false;
                TxtStandardName.Visible = false;
                label19.Visible = false;
                TxtGradeCode.Visible = false;
                TxtGradeName.Visible = false;
                label17.Visible = false;
                TxtmainItemCode.Visible = false;
                TxtMainItemName.Visible = false;
                label15.Visible = false;
                TxtServiceCode.Visible = false;
                TxtServiceName.Visible = false;
                label13.Visible = false;
                TxtSCCode.Visible = false;
                TxtSCName.Visible = false;
                label11.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label1.Visible = false;
                TxtMainGroupCode.Visible = false;
                TxtMainGroupName.Visible = false;
                label2.Visible = false;
                TxtSupplierCode.Visible = false;
                TxtSupplierName.Visible = false;
                label21.Visible = false;
                TxtOperationCode.Visible = false;
                TxtOpName.Visible = false;
                label25.Visible = false;
                checkBox1.Visible = false;

            }

            //else
            //{
            //    txtEntryNo.Visible = true;
            //    TxtEntryDate.Visible = true;
            //    label23.Visible = true;
            //    TxtStandardCode.Visible = true;
            //    TxtStandardName.Visible = true;
            //    label19.Visible = true;
            //    TxtGradeCode.Visible = true;
            //    TxtGradeName.Visible = true;
            //    label17.Visible = true;
            //    TxtmainItemCode.Visible = true;
            //    TxtMainItemName.Visible = true;
            //    label15.Visible = true;
            //    TxtServiceCode.Visible = true;
            //    TxtServiceName.Visible = true;
            //    label13.Visible = true;
            //    TxtSCCode.Visible = true;
            //    TxtSCName.Visible = true;
            //    label11.Visible = true;
            //    TxtPartCode.Visible = true;
            //    TxtPartName.Visible = true;
            //    label9.Visible = true;
            //    TxtItemCode.Visible = true;
            //    TxtItemName.Visible = true;
            //    label7.Visible = true;
            //    TxtSubGroupCode.Visible = true;
            //    TxtSubGroupName.Visible = true;
            //    label1.Visible = true;
            //    TxtMainGroupCode.Visible = true;
            //    TxtMainGroupName.Visible = true;
            //    label2.Visible = true;
            //    TxtSupplierCode.Visible = true;
            //    TxtSupplierName.Visible = true;
            //    label21.Visible = true;

            //}


        }

        private void TxtMainGroupCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtMainGroupCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void TxtSCCode_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtSCCode_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void TxtServiceCode_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxtServiceCode_Leave(object sender, EventArgs e)
        {

            label12.Visible = false;
        }

        private void TxtGradeCode_Enter(object sender, EventArgs e)
        {
            label16.Visible = true;
        }

        private void TxtGradeCode_Leave(object sender, EventArgs e)
        {
            label16.Visible = false;
        }

        private void TxtSupplierCode_Enter(object sender, EventArgs e)
        {
            label20.Visible = true;
        }

        private void TxtSupplierCode_Leave(object sender, EventArgs e)
        {
            label20.Visible = false;
        }

        private void TxtSubGroupCode_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtSubGroupCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtPartCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtPartCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtmainItemCode_Enter(object sender, EventArgs e)
        {
            label14.Visible = true;
        }

        private void TxtmainItemCode_Leave(object sender, EventArgs e)
        {
            label14.Visible = false;
        }

        private void TxtStandardCode_Enter(object sender, EventArgs e)
        {
            label18.Visible = true;
        }

        private void TxtStandardCode_Leave(object sender, EventArgs e)
        {
            label18.Visible = false;
        }

        private void txtEntryNo_Enter(object sender, EventArgs e)
        {
            label22.Visible = true;
        }

        private void txtEntryNo_Leave(object sender, EventArgs e)
        {
            label22.Visible = false;
        }

        private void TxtOperationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtOperationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Operation");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtOperationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbPurchaseSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseSummaryRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtOperationCode_Enter(object sender, EventArgs e)
        {
            label24.Visible = true;
        }

        private void TxtOperationCode_Leave(object sender, EventArgs e)
        {
            label24.Visible = false;
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void FrmPurchaseSummaryReport_Load(object sender, EventArgs e)
        {
            label21.Visible = false;
        }

    }
}
