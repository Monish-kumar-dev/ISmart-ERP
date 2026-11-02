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
    public partial class FrmItemWiseOpeningReport : Form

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
        public FrmItemWiseOpeningReport()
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
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "LocationCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationname.Text = FrmView.ListSubVar;
                        break;
                    case "Subgroup":
                        TxtRequestNo.Text = FrmView.listvar;
                        break;
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "Jobcard":
                        TxtJobcard.Text = FrmView.listvar;
                        //TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "ReturnItemCode":
                        TxtReurnItem.Text = FrmView.listvar;
                        TxtReturnItemName.Text = FrmView.ListSubVar;
                        break;
                    case "IssueItemcode":
                        TxtIssueitemcode.Text = FrmView.listvar;
                        TxtIssueItemName.Text = FrmView.ListSubVar;
                        break;
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        public void LoadReport1()
        {

           
                GrdStockInward.Rows.Count = 1;
                GrdStockInward.Cols.Count = 9;

                GrdStockInward[0, 1] = "Group Code";
                GrdStockInward[0, 2] = "Group Name";
                GrdStockInward[0, 3] = "Item Code";
                GrdStockInward[0, 4] = "Item Name";
                GrdStockInward[0, 5] = "Customer Part No";
                GrdStockInward[0, 6] = "Rate";
                GrdStockInward[0, 7] = "Quantity";
                GrdStockInward[0, 8] = "Value";


                DtDatas = BL.OpeningReport(TxtLocationCode.Text, TxtRequestNo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "Process", TxtFrom.Text, TxtToDate.Text, "", CmbType.Text);
                if (DtDatas.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDatas.Rows.Count; i++)
                    {
                        GrdStockInward.Rows.Add();
                        GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["MainGroupCode"].ToString();
                        GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["MainGroupName"].ToString();
                        GrdStockInward[i + 1, 3] = DtDatas.Rows[i]["ItemCode"].ToString();
                        GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["ItemName"].ToString();
                        GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                        GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["Rate"].ToString();
                        GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["StockQty"].ToString();
                        GrdStockInward[i + 1, 8] = Convert.ToDouble(DtDatas.Rows[i]["Rate"].ToString())*Convert.ToDouble(DtDatas.Rows[i]["StockQty"].ToString());

                    }
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Total");
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Total");
                    SW.SWRowHeaderNocomp(GrdStockInward);
                    GrdStockInward.AutoSizeCols();

                }
            
           
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                    switch (_strOpt)
                    {
                         
                        case "LocationCode":

                            if (RCmpReportType.Text == "ItemWiseOpening")
                            {

                                string str = "select distinct a.LocationCode,b.LocationName from Tbl_ItemOpenStkHd a,Tbl_Location b  where a.LocationCode=b.LocationCode ";
                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else if (RCmpReportType.Text == "JobcardWiseOpening")
                            {

                                string str = "select  distinct a. LocationCode ,b.LocationName from Tbl_OpenJobcard a,Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (RCmpReportType.Text == "SubcontractorWise")
                            {
                                string str = "select  distinct a. LocationCode ,b.LocationName from Tbl_SCOpenStock a,Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            
                            break;

                        case "Subgroup":
                            {

                                  string str = " select d.MainGroupCode,d.MainGroupName from Tbl_ItemHd c ,Tbl_MainGroup d,Tbl_ItemOpenStkHd e,Tbl_ItemOpenStkDt f where c.ItemCode=f.ItemCode and  c.MainGroup=d.MainGroupCode and e.EntryNo=f.EntryNo and e.AccYear='" + MdlAuto.StrAccYear + "' ";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "e.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }

                                    if (TxtItemCode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "f.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                    }
                                    if (CmbType.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "e.ItemType=" + "'" + CmbType.Text + "'";
                                    }

                                    SW.SWComSearch(str, "Subgroup", "d.MainGroupCode", "d.MainGroupName", this, "where", "Group Code", " Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                
                            }
                            break;
                        case "ItemCode":
                            {
                                if (RCmpReportType.Text == "ItemWiseOpening")
                                {

                                        string str = "select f.ItemCode,c.ItemName,c.CustomerPartNo from Tbl_ItemHd c ,Tbl_MainGroup d,Tbl_ItemOpenStkHd e,Tbl_ItemOpenStkDt f where c.ItemCode=f.ItemCode and c.MainGroup=d.MainGroupCode and e.EntryNo=f.EntryNo and e.ItemType='Components' and e.AccYear='" + MdlAuto.StrAccYear + "'";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "e.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }
                                        if (TxtRequestNo.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "d.MainGroupCode=" + "'" + TxtRequestNo.Text + "'";
                                        }
                                        if (CmbType.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "e.ItemType=" + "'" + CmbType.Text + "'";
                                        }

                                        SW.SWComSearch(str, "ItemCode", "f.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                
                                }
                                else if (RCmpReportType.Text == "JobcardWiseOpening")
                                {
                                    string str = "select distinct a.PartCode,b.ItemName,b.CustomerPartNo from Tbl_OpenJobcard a,Tbl_ItemHd b where a.PartCode=b.ItemCode";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtJobcard.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcard.Text + "'";
                                    }
                                    if (TxtReurnItem.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.RetItemCode=" + "'" + TxtReurnItem.Text + "'";
                                    }

                                    SW.SWComSearch(str, "ItemCode", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (RCmpReportType.Text == "SubcontractorWise")
                                {
                                    string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_SCOpenStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }
                                    if (TxtJobcard.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcard.Text + "'";
                                    }
                                    if (TxtReurnItem.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.ReturnItemCode=" + "'" + TxtReurnItem.Text + "'";
                                    }
                                    if (TxtIssueitemcode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.IssueItemCode=" + "'" + TxtIssueitemcode.Text + "'";
                                    }
                                    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            
                            }
                                break;

                        case "Jobcard":
                                {
                                    if (RCmpReportType.Text == "JobcardWiseOpening")
                                    {

                                        string str = "select distinct a.JobCardNo from Tbl_OpenJobcard a where 1=1";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }

                                        if (TxtItemCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                        }
                                        if (TxtReurnItem.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.RetItemCode=" + "'" + TxtReurnItem.Text + "'";
                                        }

                                        SW.SWComSearch(str, "Jobcard", "a.JobCardNo", "", this, "where", "JobCard No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                    }
                                    else if (RCmpReportType.Text == "SubcontractorWise")
                                    {

                                        string str = "select distinct a.JobCardNo from Tbl_SCOpenStock a where 1=1";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }

                                        if (TxtItemCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                        }
                                        if (TxtReurnItem.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.ReturnItemCode=" + "'" + TxtReurnItem.Text + "'";
                                        }
                                        if (TxtIssueitemcode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.IssueItemCode=" + "'" + TxtIssueitemcode.Text + "'";
                                        }


                                        SW.SWComSearch(str, "Jobcard", "a.JobCardNo", "", this, "where", "JobCard No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    }
                                    
                                }
                                break;

                        case "ReturnItemCode":
                                {
                                    if (RCmpReportType.Text == "JobcardWiseOpening")
                                    {

                                        string str = "select distinct a.RetItemCode,a.RetItemName from Tbl_OpenJobcard a where 1=1";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }

                                        if (TxtItemCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtItemCode.Text + "'";
                                        }
                                        if (TxtJobcard.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcard.Text + "'";
                                        }

                                        SW.SWComSearch(str, "ReturnItemCode", " a.RetItemCode", "a.RetItemName", this, "where", "Ret ItemCode", "Ret ItemName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                                    }
                                    else if (RCmpReportType.Text == "SubcontractorWise")
                                    {

                                        string str = "select distinct a.ReturnItemCode,a.ReturnItemName from Tbl_SCOpenStock a where 1=1";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }

                                        if (TxtItemCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                        }
                                        if (TxtJobcard.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcard.Text + "'";
                                        }
                                        if (TxtIssueitemcode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.IssueItemCode=" + "'" + TxtIssueitemcode.Text + "'";
                                        }


                                        SW.SWComSearch(str, "ReturnItemCode", "a.ReturnItemCode", "a.ReturnItemName", this, "where", "Return ItemCode", "Return ItemName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    }

                                }
                                break;
                        case "IssueItemcode":
                                {
                                    if (RCmpReportType.Text == "SubcontractorWise")
                                    {

                                        string str = "select distinct a.IssueItemCode,a.IssueItemName from Tbl_SCOpenStock a where 1=1";

                                        if (TxtLocationCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                        }

                                        if (TxtItemCode.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                        }
                                        if (TxtJobcard.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobcard.Text + "'";
                                        }
                                        if (TxtReurnItem.Text != "")
                                        {
                                            str = str + " " + "and" + " " + "a.ReturnItemCode=" + "'" + TxtReurnItem.Text + "'";
                                        }


                                        SW.SWComSearch(str, "IssueItemcode", "a.IssueItemCode", "a.IssueItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                    }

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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {

                            Callsearch("LocationCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                            FrmV.Show(this);
                        
                }
                else
                {
                    MessageBox.Show("Please Select Report Type");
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
                if (RCmpReportType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show(" Please Select Report Type");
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
                if (RCmpReportType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("LocationCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (RCmpReportType.Text == "ItemWiseOpening")
            {
              LoadReport1();
            }
            else if (RCmpReportType.Text == "JobcardWiseOpening")
            {
                Processjobcard();
            }
            else if (RCmpReportType.Text == "SubcontractorWise")
            {
                ProcessSubcontractor();
            }

        }
        public void Processjobcard()
        {

            GrdStockInward.Rows.Count = 1;
            GrdStockInward.Cols.Count = 9;
            GrdStockInward[0, 1] = "JobCard No";
            GrdStockInward[0, 2] = "Item Code";
            GrdStockInward[0, 3] = "Item Name";
            GrdStockInward[0, 4] = "Return Item Code";
            GrdStockInward[0, 5] = "Return Item Name";
            GrdStockInward[0, 6] = "Rate";
            GrdStockInward[0, 7] = "Quantity";
            GrdStockInward[0, 8] = "Value";

            DtDatas = BL.OpeningReport(TxtLocationCode.Text, TxtReurnItem.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnJObcard", TxtFrom.Text, TxtToDate.Text, TxtJobcard.Text,"");
            if (DtDatas.Rows.Count > 0)
            {
                for (int i = 0; i < DtDatas.Rows.Count; i++)
                {
                    GrdStockInward.Rows.Add();
                    GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["JobCardNo"].ToString();
                    GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["PartCode"].ToString();
                    GrdStockInward[i + 1, 3] = DtDatas.Rows[i]["PartName"].ToString();

                    GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["RetItemCode"].ToString();
                    GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["RetItemName"].ToString();
                    GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["Rate"].ToString();
                    GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["Qty"].ToString();
                    GrdStockInward[i + 1, 8] = Convert.ToDouble(DtDatas.Rows[i]["Rate"].ToString())*Convert.ToDouble(DtDatas.Rows[i]["Qty"].ToString());
                }
                GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Total");
                GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Total");
                SW.SWRowHeaderNocomp(GrdStockInward);
                GrdStockInward.AutoSizeCols();

            }


        }
        public void ProcessSubcontractor()
        {

            GrdStockInward.Rows.Count = 1;
            GrdStockInward.Cols.Count = 13;
            GrdStockInward[0, 1] = "SC Code";
            GrdStockInward[0, 2] = "SC Name";
            GrdStockInward[0, 3] = "Jobcard No";
            GrdStockInward[0, 4] = "Item Code";
            GrdStockInward[0, 5] = "Item Name";
            GrdStockInward[0, 6] = "Issue ItemCode";
            GrdStockInward[0, 7] = "Issue ItemName";
            GrdStockInward[0, 8] = "Return ItemCode";
            GrdStockInward[0, 9] = "Return ItemName";
            GrdStockInward[0, 10] = "Rate";
            GrdStockInward[0, 11] = "Quantity";
            GrdStockInward[0, 12] = "Value";


            DtDatas = BL.OpeningReport(TxtLocationCode.Text, TxtIssueitemcode.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnSubctractor", TxtFrom.Text, TxtToDate.Text, TxtJobcard.Text, TxtReurnItem.Text);
            if (DtDatas.Rows.Count > 0)
            {
                for (int i = 0; i < DtDatas.Rows.Count; i++)
                {
                    GrdStockInward.Rows.Add();
                    GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["SCCode"].ToString();
                    GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["PartyName"].ToString();
                    GrdStockInward[i + 1, 3] = DtDatas.Rows[i]["JobcardNo"].ToString();

                    GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["ItemCode"].ToString();
                    GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["ItemName"].ToString();
                    GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["IssueItemCode"].ToString();
                    GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["IssueItemName"].ToString();
                    GrdStockInward[i + 1, 8] = DtDatas.Rows[i]["ReturnItemCode"].ToString();
                    GrdStockInward[i + 1, 9] = DtDatas.Rows[i]["ReturnItemName"].ToString();
                    GrdStockInward[i + 1, 10] = "0";
                    GrdStockInward[i + 1, 11] = DtDatas.Rows[i]["IssueQty"].ToString();
                    GrdStockInward[i + 1, 12] = 0* Convert.ToDouble(DtDatas.Rows[i]["IssueQty"].ToString());
               
                }
                GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Total");
                GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total");
                SW.SWRowHeaderNocomp(GrdStockInward);
                GrdStockInward.AutoSizeCols();

            }


        }
        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdStockInward.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationname.Clear();          
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtRequestNo.Clear();
            TxtJobcard.Clear();
            TxtReurnItem.Clear();
            TxtReturnItemName.Clear();
            TxtIssueitemcode.Clear();
            TxtIssueItemName.Clear();
            RCmpReportType.SelectedIndex = -1;
            CmbType.SelectedIndex = -1;
            GrdStockInward.Rows.Count = 1;
           // CmbType.SelectedIndex = -1;
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                
                    Callsearch("Subgroup");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Subgroup");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                             MessageBox.Show("Select Report Type");
                }




            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Subgroup");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                   MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                }
                else
                {
                   MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                             MessageBox.Show("Select Report Type");
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (RCmpReportType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                             MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SupplierCode");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SupplierCode");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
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

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupplierCode");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmReceivingInspectionRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void FrmGeneralMaterialVsIssue_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void RCmpReportType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (RCmpReportType.Text == "ItemWiseOpening")
            {
                CmbType.Visible = true;
                label4.Visible = true;
                label1.Visible = true;
                TxtRequestNo.Visible = true;
                label8.Visible = false;
                    TxtJobcard.Visible=false;
                    label9.Visible = false;
                    TxtReurnItem.Visible = false;
                    TxtReturnItemName.Visible = false;
                    label10.Visible = false;
                    TxtIssueitemcode.Visible = false;
                    TxtIssueItemName.Visible = false;

            }
            else if (RCmpReportType.Text == "JobcardWiseOpening")
            {
                label8.Visible = true;
                TxtJobcard.Visible = true;
                label9.Visible = true;
                TxtReurnItem.Visible = true;
                TxtReturnItemName.Visible = true;
                CmbType.Visible = false;
                label4.Visible = false;
                label1.Visible = false;
                TxtRequestNo.Visible = false;
                label10.Visible = false;
                TxtIssueitemcode.Visible = false;
                TxtIssueItemName.Visible = false;
             
            }
            else if (RCmpReportType.Text == "SubcontractorWise")
            {
                label10.Visible = true;
                TxtIssueitemcode.Visible = true;
                TxtIssueItemName.Visible = true;
                label8.Visible = true;
                TxtJobcard.Visible = true;
                label9.Visible = true;
                TxtReurnItem.Visible = true;
                TxtReturnItemName.Visible = true;
                CmbType.Visible = false;
                label4.Visible = false;
                label1.Visible = false;
                TxtRequestNo.Visible = false;
            }
        }

        private void TxtJobcard_DoubleClick(object sender, EventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                Callsearch("Jobcard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Jobcard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Jobcard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtReurnItem_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ReturnItemCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
            FrmV.Show(this);
        }

        private void TxtReurnItem_KeyDown(object sender, KeyEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtReurnItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtIssueitemcode_DoubleClick(object sender, EventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                Callsearch("IssueItemcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtIssueitemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("IssueItemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void TxtIssueitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (RCmpReportType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("IssueItemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemWiseOpening");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
            
         
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtToDate);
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

      
    }
}
