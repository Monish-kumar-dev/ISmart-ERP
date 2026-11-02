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

namespace SWOT_MFG
{
    public partial class FrmMatRetSum : Form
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

        public FrmMatRetSum()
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
                    case "JobCardNo":
                       
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssueNo.Text == "" && TxtMrnNo.Text =="")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "'and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "Where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssueNo.Text == "" && TxtMrnNo.Text =="")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "Where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssueNo.Text != "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.IssueNo='" + TxtIssueNo.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssueNo.Text == "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssueNo.Text != "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.IssueNo='" + TxtIssueNo.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssueNo.Text == "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssueNo.Text != "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.IssueNo='" + TxtIssueNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssueNo.Text != "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT a.JobCardNo,a.ReturnNo from Tbl_MatReturnDt a,Tbl_MatReturnHd b where b.ReturnNo=a.ReturnNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.IssueNo='" + TxtIssueNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' b.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "a.ReturnNo", this, "where", "JobCard No", "Return No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        

                        break;

                    case "ItemCode":

                            if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtMrnNo.Text == "" && TxtIssueNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtMrnNo.Text == "" && TxtIssueNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtMrnNo.Text != "" && TxtIssueNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtMrnNo.Text == "" && TxtIssueNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.IssueNo='" + TxtIssueNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtMrnNo.Text != "" && TxtIssueNo.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.ReturnNo='" + TxtMrnNo.Text + "'and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtMrnNo.Text == "" && TxtIssueNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.IssueNo='" + TxtIssueNo.Text + "'and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtMrnNo.Text != "" && TxtIssueNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.IssueNo='" + TxtIssueNo.Text + "'and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtMrnNo.Text != "" && TxtIssueNo.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName from  Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.IssueNo='" + TxtIssueNo.Text + "'and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                     
                        break;

                    case "IssueNo":
                       
                            if (TxtLocCode.Text != "" && TxtJobCardNo.Text =="" && TxtItemCode.Text == "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtItemCode.Text == "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtItemCode.Text != "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtItemCode.Text == "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtItemCode.Text != "" && TxtMrnNo.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtItemCode.Text == "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtItemCode.Text != "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtItemCode.Text != "" && TxtMrnNo.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.IssueNo,a.IssueDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b  where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "IssueNo", "a.IssueNo", "a.IssueDt", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        break;

                    case "MRNNo":
                        
                            if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtIssueNo.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtIssueNo.Text == "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtIssueNo.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.IssueNo='" + TxtIssueNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtIssueNo.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtIssueNo.Text != "" && TxtItemCode.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.IssueNo='" + TxtIssueNo.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtIssueNo.Text == "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text == "" && TxtIssueNo.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.IssueNo='" + TxtIssueNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtJobCardNo.Text != "" && TxtIssueNo.Text != "" && TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnHd a,Tbl_MatReturnDt b where a.ReturnNo=b.ReturnNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.IssueNo='" + TxtIssueNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "JobCardNo":
                        TxtJobCardNo.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "IssueNo":
                        TxtIssueNo.Text = FrmView.listvar;
                        break;
                        
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "MRNNo":
                        TxtMrnNo.Text = FrmView.listvar;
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


        public void LoadReport(string LocationCode)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                int j = 0;
                dt = BL.SelectMatRetSum(TxtLocCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, TxtIssueNo.Text, TxtMrnNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear, "BtnProcess","","");
                    if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdMatRetSum.Rows.Add();
                        GrdMatRetSum[i, 1] = dt.Rows[i - 1]["JobCardNo"].ToString();
                        GrdMatRetSum[i, 2] = dt.Rows[i - 1]["ProductCode"].ToString();
                        GrdMatRetSum[i, 3] = dt.Rows[i - 1]["ProductName"].ToString();
                        GrdMatRetSum[i, 4] = dt.Rows[i - 1]["ItemCode"].ToString();
                        GrdMatRetSum[i, 5] = dt.Rows[i - 1]["ItemName"].ToString();
                        GrdMatRetSum[i, 6] = dt.Rows[i - 1]["IssueQty"].ToString();
                        GrdMatRetSum[i, 7] = dt.Rows[i - 1]["ReturnQty"].ToString();
                        GrdMatRetSum[i, 8] = dt.Rows[i - 1]["UOM"].ToString();
                        GrdMatRetSum[i, 9] = dt.Rows[i - 1]["ReturnType"].ToString();
                        GrdMatRetSum[i, 10] = dt.Rows[i - 1]["Reason"].ToString();
                        j++;

                    }

                    SW.SWRowHeaderNocomp(GrdMatRetSum);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport(TxtLocCode.Text);
        }

        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void button1_Click(object sender, EventArgs e)
        {
            TxtJobCardNo.Clear();
            TxtIssueNo.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtMrnNo.Clear();
            GrdRejStock.Rows.Clear();
            GrdMatRetSum.Rows.Count = 1;
            CmbExport.Text = "Excel";
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (CmbExport.Text == "Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    
                    GrdMatRetSum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
            }
        }


        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
              
                else
                {
                    Callsearch("IssueNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("IssueNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
              
                else
                {
                    Callsearch("IssueNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("MRNNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MRNNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("MRNNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetSum");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatRetSum_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatRetSum_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmMatRetSum_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFormColor(this);
                //SW.SWLabelColor(this);
                SW.SWGridColor(GrdRejStock);
                SW.SWRowHeaderNocomp(GrdMatRetSum);
                GrdMatRetSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                GrdMatRetSum.Rows.Count = 1;
                TxtLocCode.Focus();
                TxtAccountYear.Text = SW.AccountYear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
    }
}



            
      