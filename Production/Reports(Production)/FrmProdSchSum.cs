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
    public partial class FrmProdSchSum : Form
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

        public FrmProdSchSum()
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
                    case "JobOrderNo":
                       
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and  a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "'and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "Where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "Where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text != "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text == "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroupCode='" +TxtSubCode.Text+ "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text != "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text == "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text != "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text != "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct b.GrdJobOrderNo,a.JobOrderDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobOrderNo", "b.GrdJobOrderNo", "a.JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                           
                        break;

                    case "ItemCode":

                            if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtJCNo.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode  and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtJCNo.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtJCNo.Text != "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtJCNo.Text == "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtJCNo.Text != "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtJCNo.Text == "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtJCNo.Text != "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtJCNo.Text != "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct c.ItemCode,d.ItemName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "ItemCode", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                           
                        break;
                        
                    case "JCNo":

                        if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode  and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "Jc No", "JC FromDate", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text == "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text != "" && TxtSubCode.Text == "")
                            {
                                SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text == "" && TxtSubCode.Text != "")
                            {
                                SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text != "" && TxtSubCode.Text == "")
                        {
                            SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text == "" && TxtSubCode.Text != "")
                        {
                            SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text != "" && TxtSubCode.Text != "")
                        {
                            SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text != "" && TxtSubCode.Text != "")
                        {
                            SW.SWComSearch("select distinct a.JCNo,a.JCFromDt,a.JCToDt from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and b.SubGroupCode='" + TxtSubCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JCNo", "a.JCNo", "a.JCFromDt", this, "where", "JC No", "JC Date", "Desc", "a.JCToDt", "JC ToDate", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SubGroupCode":

                        if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text == "" && TxtJCNo.Text == "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode  and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text == "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "a.JCToDt", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text != "" && TxtJCNo.Text == "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text == "" && TxtJCNo.Text != "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text == "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text == "" && TxtJCNo.Text != "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text == "" && TxtItemCode.Text != "" && TxtJCNo.Text != "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "" && TxtProdSchNo.Text != "" && TxtItemCode.Text != "" && TxtJCNo.Text != "")
                        {
                            SW.SWComSearch("select distinct d.SubGroup,e.SubGroupName from Tbl_JobOrderHd a,Tbl_JobOrderDt b,ViwProdSchStatus c,Tbl_ItemHd d,Tbl_ItemSubGroup e where a.JobOrderNo=b.JobOrderNo and b.GrdJobOrderNo=c.JobOrderNo and c.ItemCode=d.ItemCode and d.SubGroup=e.SubGroupCode and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.GrdJobOrderNo='" + TxtProdSchNo.Text + "' and c.ItemCode='" + TxtItemCode.Text + "' and a.JCNo='" + TxtJCNo.Text + "' and a.JobOrderDt between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "SubGroupCode", "d.SubGroup", "e.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "JobOrderNo":
                        TxtProdSchNo.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "JCNo":
                        TxtJCNo.Text = FrmView.listvar;
                        break;
                        
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SubGroupCode":
                        TxtSubCode.Text = FrmView.listvar;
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
                GrdProdSchSum.Cols.Count = 12;
                GrdProdSchSum.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                int j = 0;
                dt = BL.SelectProdSchSum(TxtLocCode.Text, TxtJCNo.Text, TxtItemCode.Text, TxtProdSchNo.Text,TxtSubCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear, "BtnProcess");
                    if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdProdSchSum.Rows.Add();
                        GrdProdSchSum[i, 1] = dt.Rows[i - 1]["GrdJobOrderNo"].ToString();
                        GrdProdSchSum[i, 2] = dt.Rows[i - 1]["JobOrderDt"].ToString();
                        GrdProdSchSum[i, 3] = dt.Rows[i - 1]["JCNo"].ToString();
                        GrdProdSchSum[i, 4] = dt.Rows[i - 1]["ItemCode"].ToString();
                        GrdProdSchSum[i, 5] = dt.Rows[i - 1]["ItemName"].ToString();
                        GrdProdSchSum[i, 6] = dt.Rows[i - 1]["SchQty"].ToString();
                        GrdProdSchSum[i, 7] = dt.Rows[i - 1]["JobCardQty"].ToString();
                        GrdProdSchSum[i, 8] = dt.Rows[i - 1]["JobIniQty"].ToString();
                        GrdProdSchSum[i, 9] = dt.Rows[i - 1]["prodQty"].ToString();
                        //GrdProdSchSum[i, 10] = dt.Rows[i - 1]["RejectQty"].ToString();
                        //GrdProdSchSum[i, 11] = dt.Rows[i - 1]["ReWorkQty"].ToString();
                        
                        j++;
                       
                       

                    }
                   

                    SW.SWRowHeaderNocomp(GrdProdSchSum);
                    SubTotal1();
                    SubTotal2();
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SubTotal1()
        {
            double OutQty = 0.00, InnQty = 0.00, TotalQty = 0.00;
            for (int i = 1; i < GrdProdSchSum.Rows.Count; i++)
            {

                InnQty = Convert.ToDouble(GrdProdSchSum[i, 7]);
                OutQty = Convert.ToDouble(GrdProdSchSum[i, 9]);
                TotalQty = InnQty - OutQty;
                GrdProdSchSum[i, 10] = TotalQty.ToString().Substring(0);
                //if (Convert.ToDouble(GrdProdSchSum[i, 10]) != 0)
                //{
                //    CellStyle cs = GrdProdSchSum.Styles.Add("ProdPendQty");
                //    cs.BackColor = Color.Red;
                //    cs.ForeColor = Color.White;

                //    GrdProdSchSum.SetCellStyle(GrdProdSchSum.Rows.Count - 1, 10, GrdProdSchSum.Styles["ProdPendQty"]);
                //}
               
            }

        }

        private void SubTotal2()
        {
            double OutQty = 0.00, InnQty = 0.00, TotalQty = 0.00;
            for (int i = 1; i < GrdProdSchSum.Rows.Count; i++)
            {

                InnQty = Convert.ToDouble(GrdProdSchSum[i, 6]);
                OutQty = Convert.ToDouble(GrdProdSchSum[i, 7]);
                TotalQty = InnQty - OutQty;
                GrdProdSchSum[i, 11] = TotalQty.ToString().Substring(0);
                //if (Convert.ToDouble(GrdProdSchSum[i, 11]) != 0)
                //{
                //    CellStyle cs = GrdProdSchSum.Styles.Add("SchPendQty");
                //    cs.BackColor = Color.Red;
                //    cs.ForeColor = Color.White;

                //    GrdProdSchSum.SetCellStyle(GrdProdSchSum.Rows.Count - 1, 11, GrdProdSchSum.Styles["SchPendQty"]);
                //}
                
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;


                    TxtItemCode.Clear();
                    TxtItemName.Clear();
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
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            MessageBox.Show("Select The Location Code", SW.strCompanyName);
                            TxtLocCode.Focus();
                        }
                        else
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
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
            TxtProdSchNo.Clear();
            TxtJCNo.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtSubCode.Clear();
            GrdRejStock.Rows.Clear();
            GrdProdSchSum.Rows.Count = 1;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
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
                GrdProdSchSum.Rows.Count = 1;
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
                GrdProdSchSum.Rows.Count = 1;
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
                GrdProdSchSum.Rows.Count = 1;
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
                    
                    GrdProdSchSum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                GrdProdSchSum.Rows.Count = 1;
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
                SW.SWRowHeaderNocomp(GrdProdSchSum);
                GrdProdSchSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                GrdProdSchSum.Rows.Count = 1;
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

        private void TxtProdSchNo_DoubleClick(object sender, EventArgs e)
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
                    Callsearch("JobOrderNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdSchNo_Enter(object sender, EventArgs e)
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

        private void TxtProdSchNo_Leave(object sender, EventArgs e)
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

        private void TxtProdSchNo_KeyDown(object sender, KeyEventArgs e)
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
                        Callsearch("JobOrderNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtProdSchNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobOrderNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                    TxtProdSchNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdSchNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdProdSchSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_DoubleClick(object sender, EventArgs e)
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
                    Callsearch("JCNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_Enter(object sender, EventArgs e)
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

        private void TxtJCNo_Leave(object sender, EventArgs e)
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

        private void TxtJCNo_KeyDown(object sender, KeyEventArgs e)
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
                        Callsearch("JCNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtJCNo.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("JCNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtJCNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdProdSchSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_DoubleClick(object sender, EventArgs e)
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
                    Callsearch("SubGroupCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_KeyDown(object sender, KeyEventArgs e)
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
                        Callsearch("SubGroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtSubCode.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("SubGroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSchSumm");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtSubCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
    }
}



            
      