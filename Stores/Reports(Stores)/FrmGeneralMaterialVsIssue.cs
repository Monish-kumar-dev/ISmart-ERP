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
    public partial class FrmGeneralMaterialVsIssue : Form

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
        public FrmGeneralMaterialVsIssue()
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
                    case "RequestNo":
                        TxtRequestNo.Text = FrmView.listvar;
                        break;
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "Department":
                        txtdeptCode.Text = FrmView.listvar;
                        txtDeptName.Text = FrmView.ListSubVar;
                        break;
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LoadReport3()
        {

            if (TxtLocationCode.Text != "")
            {
                GrdStockInward.Rows.Count = 1;
                GrdStockInward.Cols.Count = 6;
                GrdStockInward[0, 1] = "Location Code";
                GrdStockInward[0, 2] = "Item Code";
                GrdStockInward[0, 3] = "Item Name";
                GrdStockInward[0, 4] = "Customer Part No";               
                GrdStockInward[0, 5] = "Qty";
                
                DtDatas = BL.SelectMatReqVsIssues(TxtLocationCode.Text,"", TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess1","","","");
                if (DtDatas.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDatas.Rows.Count; i++)
                    {
                        GrdStockInward.Rows.Add();
                        GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                        GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["ItemCode"].ToString();
                        GrdStockInward[i + 1, 3] = DtDatas.Rows[i]["ItemName"].ToString();
                        GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["CustomerPartNo"].ToString();                       
                        GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["Qty"].ToString();
                    


                    }
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Total Qty");
                    SW.SWRowHeaderNocomp(GrdStockInward);
                    GrdStockInward.AutoSizeCols();

                }
            }

            else
            {
                MessageBox.Show("Please Select LoactionCode ");
                return;
            }
        }
        public void LoadReport1()
        {
          
                if (TxtLocationCode.Text != "")
                {
                    GrdStockInward.Rows.Count = 1;
                    GrdStockInward.Cols.Count = 11;
                    GrdStockInward[0, 1] = "Location Code";
                    GrdStockInward[0, 2] = "Request No";
                    GrdStockInward[0, 3] = "Request Date";
                    GrdStockInward[0, 4] = "Department Code";
                    GrdStockInward[0, 5] = "Department Name";
                    GrdStockInward[0, 6] = "Item Code";
                    GrdStockInward[0, 7] = "Item Name";
                    GrdStockInward[0, 8] = "Customer Part No";
                    GrdStockInward[0, 9] = "Qty";
                    GrdStockInward[0, 10] = "Uom";
                    //GrdStockInward[0, 11] = "Inspection Qty";


                    DtDatas = BL.SelectMatReqVsIssues(TxtLocationCode.Text, TxtRequestNo.Text,TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess","","",txtdeptCode.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdStockInward.Rows.Add();
                            GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["RequestNo"].ToString();
                            if (DtDatas.Rows[i]["RequestDate"].ToString() != "" && DtDatas.Rows[i]["RequestDate"].ToString() != null)
                            {
                                GrdStockInward[i + 1, 3] = Convert.ToDateTime(DtDatas.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GrdStockInward[i + 1, 3] = "";
                            }
                            //GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["GRNNo"].ToString();
                            //if (DtDatas.Rows[i]["GRNDt"].ToString() != "" && DtDatas.Rows[i]["GRNDt"].ToString() != null)
                            //{
                            //    GrdStockInward[i + 1, 5] = Convert.ToDateTime(DtDatas.Rows[i]["GRNDt"].ToString()).ToString("dd/MM/yyyy");
                            //}
                            //else
                            //{
                            //    GrdStockInward[i + 1, 5] = "";
                            //}


                            GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["DepartmentCode"].ToString();
                            GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["DepartmentName"].ToString();
                            GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdStockInward[i + 1, 8] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdStockInward[i + 1, 9] = DtDatas.Rows[i]["Qty"].ToString();
                            GrdStockInward[i + 1, 10] = DtDatas.Rows[i]["Uom"].ToString();


                        }
                        GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Total Qty");                       
                        SW.SWRowHeaderNocomp(GrdStockInward);
                        GrdStockInward.AutoSizeCols();

                    }
                }
     
            else
            {
                MessageBox.Show("Please Select LocationCode ");
                return;
            }
        }
        public void LoadReport2()
        {

            if (TxtLocationCode.Text != "")
            {
                GrdStockInward.Rows.Count = 1;
                GrdStockInward.Cols.Count = 15;
                GrdStockInward[0, 1] = "Location Code";
                GrdStockInward[0, 2] = "Issue No";
                GrdStockInward[0, 3] = "Issue Date";
                GrdStockInward[0, 4] = "Request No";
                GrdStockInward[0, 5] = "Request Date";
                GrdStockInward[0, 6] = "Department";
                GrdStockInward[0, 7] = "Department Name";
                GrdStockInward[0, 8] = "Item Code";
                GrdStockInward[0, 9] = "Item Name";
                GrdStockInward[0, 10] = "Customer Part No";
                GrdStockInward[0, 11] = "Request Qty";
                GrdStockInward[0, 12] = "Issue Qty";
                GrdStockInward[0, 13] = "Pending Qty";
                GrdStockInward[0, 14] = "Value";


                DtDatas = BL.SelectMatReqVsIssues(TxtLocationCode.Text, TxtRequestNo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "Process", TxtFrom.Text, TxtToDate.Text,txtdeptCode.Text);
                if (DtDatas.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDatas.Rows.Count; i++)
                    {
                        GrdStockInward.Rows.Add();
                        GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                        GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["IssueNo"].ToString();
                        if (DtDatas.Rows[i]["IssueDate"].ToString() != "" && DtDatas.Rows[i]["IssueDate"].ToString() != null)
                        {
                            GrdStockInward[i + 1, 3] = Convert.ToDateTime(DtDatas.Rows[i]["IssueDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdStockInward[i + 1, 3] = "";
                        }
                        GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["RequestNo"].ToString();
                        if (DtDatas.Rows[i]["RequestDate"].ToString() != "" && DtDatas.Rows[i]["RequestDate"].ToString() != null)
                        {
                            GrdStockInward[i + 1, 5] = Convert.ToDateTime(DtDatas.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdStockInward[i + 1, 5] = "";
                        }


                        GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["Department"].ToString();
                        GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["DepartmentName"].ToString();
                        GrdStockInward[i + 1, 8] = DtDatas.Rows[i]["ItemCode"].ToString();
                        GrdStockInward[i + 1, 9] = DtDatas.Rows[i]["ItemName"].ToString();
                        GrdStockInward[i + 1, 10] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                        GrdStockInward[i + 1, 11] = DtDatas.Rows[i]["ReqQty"].ToString();
                        GrdStockInward[i + 1, 12] = DtDatas.Rows[i]["IssQty"].ToString();
                        GrdStockInward[i + 1, 13] = DtDatas.Rows[i]["PendingQty"].ToString();
                        GrdStockInward[i + 1, 14] = DtDatas.Rows[i]["Value"].ToString();



                    }
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Total Qty");
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total Qty");
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Total Qty");
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Total Qty"); 
                    SW.SWRowHeaderNocomp(GrdStockInward);
                    GrdStockInward.AutoSizeCols();

                }
            }
            else
            {
                MessageBox.Show("Please Select LocationCode ");
                return;
            }
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "LocationCode":
                        {
                            if (CmbType.Text == "Pending details")
                            {
                                string str = "  select distinct b.LocationCode,e.LocationName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b, Tbl_DepartmentMaster c,Tbl_ItemHd d,Tbl_Location e where  a.RequestNo=b.RequestNo and b.DepartmentCode=c.DepartmentCode and a.Itemcode=d.ItemCode and b.LocationCode=e.LocationCode and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.DepartmentCode=" + "'" + txtdeptCode.Text + "'";
                                }

                                SW.SWComSearch(str, "LocationCode", "b.LocationCode", "e.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if (CmbType.Text == "Summary details")
                            {
                                string str = "Select distinct a.LocationCode,e.LocationName from Tbl_GenMatIssHd a,Tbl_GenMatIssDt b,Tbl_DepartmentMaster c,Tbl_ItemHd d,Tbl_Location e where a.IssueNo=b.IssueNo and a.Department=c.DepartmentCode and b.ItemCode=d.ItemCode and a.LocationCode=e.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.department=" + "'" + txtdeptCode.Text + "'";
                                }

                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "e.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
 
                            }

                            else if (CmbType.Text == "Cumulative details")
                            {
                                string str = " select distinct b.Locationcode,d.LocationName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,ViwItemAllDetails c, Tbl_Location d where a.RequestNo=b.RequestNo and a.ItemCode=c.ItemCode and a.LocationCode=d.LocationCode and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "LocationCode", "b.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            }
                        break;
                 
                    case "RequestNo":
                        {
                            if (CmbType.Text == "Pending details")
                            {
                                string str = "select distinct a.RequestNo,a.RequestDate from ViwGMReqIssPnd a,Tbl_GenMatReqHd b, Tbl_DepartmentMaster c,Tbl_ItemHd d where  a.RequestNo=b.RequestNo and b.DepartmentCode=c.DepartmentCode and a.Itemcode=d.ItemCode  and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.DepartmentCode=" + "'" + txtdeptCode.Text + "'";
                                }


                                SW.SWComSearch(str, "RequestNo", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbType.Text == "Summary details")
                            {
                                string str = " Select distinct a.RequestNo,a.RequestDate from Tbl_GenMatIssHd a,Tbl_GenMatIssDt b,Tbl_DepartmentMaster c,Tbl_ItemHd d where a.IssueNo=b.IssueNo and a.Department=c.DepartmentCode and b.ItemCode=d.ItemCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Department=" + "'" + txtdeptCode.Text + "'";
                                }

                                SW.SWComSearch(str, "RequestNo", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbType.Text == "Cumulative details")
                            {
                                string str = "  select distinct b.RequestNo,b.RequestDate from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,ViwItemAllDetails c,Tbl_Location d where a.RequestNo=b.RequestNo and a.ItemCode=c.ItemCode and a.LocationCode=d.LocationCode  and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }


                                SW.SWComSearch(str, "RequestNo", "b.RequestNo", "b.RequestDate", this, "where", "Request No", "Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            }
                        break;
                    case "ItemCode":
                        {
                            if (CmbType.Text == "Pending details")
                            {
                                string str = "select distinct a.ItemCode ,d.ItemName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b, Tbl_DepartmentMaster c,Tbl_ItemHd d where  a.RequestNo=b.RequestNo and b.DepartmentCode=c.DepartmentCode and a.Itemcode=d.ItemCode  and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                               
                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }

                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.DepartmentCode=" + "'" + txtdeptCode.Text + "'";
                                }

                                SW.SWComSearch(str, "ItemCode", "a.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if(CmbType.Text == "Summary details")
                            {
                                string str = "Select distinct b.ItemCode,d.ItemName from Tbl_GenMatIssHd a,Tbl_GenMatIssDt b,Tbl_DepartmentMaster c,Tbl_ItemHd d where a.IssueNo=b.IssueNo and a.Department=c.DepartmentCode and b.ItemCode=d.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                               
                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }

                                if (txtdeptCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Department=" + "'" + txtdeptCode.Text + "'";
                                }


                                SW.SWComSearch(str, "ItemCode", "b.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                           else if (CmbType.Text == "Cumulative details")
                            {
                                string str = " select distinct a.ItemCode,c.ItemName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,ViwItemAllDetails c,Tbl_Location d where a.RequestNo=b.RequestNo and a.ItemCode=c.ItemCode and a.LocationCode=d.LocationCode and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }


                                SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;
                    case "Department":
                        {
                            if (CmbType.Text == "Summary details")
                            {
                                string str = "select distinct a.Department ,c.DepartmentName from Tbl_GenMatIssHd a,Tbl_GenMatIssDt b,Tbl_DepartmentMaster c where a.IssueNo=b.IssueNo and a.Department=c.DepartmentCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }


                                SW.SWComSearch(str, "Department", "a.Department", "c.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if (CmbType.Text == "Pending details")
                            {
                                string str = "select distinct a.DepartmentCode,b.DepartmentName from Tbl_GenMatReqHd a,Tbl_DepartmentMaster b,ViwGMReqIssPnd c where a.RequestNo=c.RequestNo and a.DepartmentCode=b.DepartmentCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }



                                SW.SWComSearch(str, "Department", "a.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            //else if (CmbType.Text == "Cumulative details")
                            //{
                            //    string str = " select distinct a.ItemCode,c.ItemName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,ViwItemAllDetails c,Tbl_Location d where a.RequestNo=b.RequestNo and a.ItemCode=c.ItemCode and a.LocationCode=d.LocationCode and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                            //    if (TxtLocationCode.Text != "")
                            //    {
                            //        str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            //    }

                            //    if (TxtRequestNo.Text != "")
                            //    {
                            //        str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                            //    }


                            //    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}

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
                if (CmbType.Text != "")
                {

                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "Pending details")
                {
                    LoadReport1();
                }
                else if (CmbType.Text == "Summary details")
                {
                    LoadReport2();
                }
                else if (CmbType.Text == "Cumulative details")
                {
                    LoadReport3();
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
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
            txtdeptCode.Clear();
            txtDeptName.Clear();
            GrdStockInward.Rows.Count = 1;
           // CmbType.SelectedIndex = -1;
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("RequestNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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
            if (CmbType.Text == "Pending details")
            {
                TxtRequestNo.Visible = true;
                label1.Visible = true;
                label6.Visible = true;
                txtdeptCode.Visible = true;
                txtDeptName.Visible = true;
            }
            else if (CmbType.Text == "Summary details")
            {
                TxtRequestNo.Visible = true;
                label1.Visible = true;
                label6.Visible = true;
                txtdeptCode.Visible = true;
                txtDeptName.Visible = true;
            }
            else if (CmbType.Text == "Cumulative details")
            {
                label1.Visible = false;
                TxtRequestNo.Visible = false;
                label6.Visible = false;
                txtdeptCode.Visible = false;
                txtDeptName.Visible = false;
            }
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

        private void txtdeptCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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

        private void txtdeptCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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

        private void txtdeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialVsRequestIssue");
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

       
       
    }
}
