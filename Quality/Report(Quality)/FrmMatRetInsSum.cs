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
    public partial class FrmMatRetInsSum : Form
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

        public FrmMatRetInsSum()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtLocCode.ForeColor = Color.Gray;
            TxtLocCode.Text = "Press F1 For Help";
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);

            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);

            TxtMrnNo.ForeColor = Color.Gray;
            TxtMrnNo.Text = "Press F1 For Help";
            this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
            this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);

            txtMainGroupName.ForeColor = Color.Gray;
            txtMainGroupName.Text = "Press F1 For Help";
            this.txtMainGroupName.Leave += new System.EventHandler(this.txtMainGroupName_Leave);
            this.txtMainGroupName.Enter += new System.EventHandler(this.txtMainGroupName_Enter);


            txtSubGroupName.ForeColor = Color.Gray;
            txtSubGroupName.Text = "Press F1 For Help";
            this.txtSubGroupName.Leave += new System.EventHandler(this.txtSubGroupName_Leave);
            this.txtSubGroupName.Enter += new System.EventHandler(this.txtSubGroupName_Enter);

            TxtInspNo.ForeColor = Color.Gray;
            TxtInspNo.Text = "Press F1 For Help";
            this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
            this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);

            TxtJobCardNo.ForeColor = Color.Gray;
            TxtJobCardNo.Text = "Press F1 For Help";
            this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
            this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);

        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "JobCardNo":

                        if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "Press F1 For Help" && txtSub.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "'and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "Where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "Press F1 For Help" && txtSub.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "Where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "Press F1 For Help" && txtSub.Text == "Press F1 For Help")
                            {
                                SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "Press F1 For Help" && txtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup= '" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup= '" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup= '" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c where a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b, Tbl_ItemHd c where   a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b, Tbl_ItemHd c where   a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b, Tbl_ItemHd c where   a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtInspNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.JobCardNo,a.InspectionNo from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='" + TxtItemCode.Text + "' and b.InspectionNo='" + TxtInspNo.Text + "' and b.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobCardNo", "a.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "ItemCode":

                        if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")                                                                                                                                                                                                                                                                                                                                                                                                
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                         else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and c.MainGroup='" + txtMain.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and c.SubGroup='" + txtSub.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "'and c.MainGroup='" + txtMain.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and c.MainGroup='" + txtMain.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and c.SubGroup='" + txtSub.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and c.MainGroup='" + txtMain.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "'and c.SubGroup='" + txtSub.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.txtSub='" + txtSub.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and c.SubGroup='" + txtSub.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "'and c.SubGroup='" + txtSub.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.InspectionNo='" + TxtInspNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtMrnNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "'and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "'and a.ReturnNo='" + TxtMrnNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtMrnNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT b.ItemCode,b.ItemName,c.CustomerPartNo from  Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          

                    case "InspNo":

                        if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and'" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and convert(datetime,'" + (TxtTo.Text) + "',103)", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and convert(datetime,'" + (TxtTo.Text) + "',103)", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and convert(datetime,'" + (TxtTo.Text) + "',103)", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "'and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.SubGroup='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.MainGroup='" + txtMain.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text == "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and c.SubGroup='" + txtSub.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && TxtMrnNo.Text != "Press F1 For Help" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.InspectionNo,a.InspectionDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.ReturnNo='" + TxtMrnNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "InspNo", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;

                    case "MRNNo":

                        if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  a.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and a.AccYear='" + TxtAccountYear.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text == "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text == "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text == "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text == "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text == "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocCode.Text != "Press F1 For Help" && TxtJobCardNo.Text != "Press F1 For Help" && TxtInspNo.Text != "Press F1 For Help" && TxtItemCode.Text != "" && txtMain.Text != "" && txtSub.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.ReturnNo,a.ReturnDt from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b ,Tbl_ItemHd c where  b.ItemCode=c.ItemCode and a.InspectionNo=b.InspectionNo and  a.AccYear='" + TxtAccountYear.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' and c.MainGroup='" + txtMain.Text + "' and a.LocationCode='" + TxtLocCode.Text + "' and a.InspectionNo='" + TxtInspNo.Text + "' and b.ItemCode='" + TxtItemCode.Text + "' and c.SubGroup='" + txtSub.Text + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MRNNo", "a.ReturnNo", "a.ReturnDt", this, "where", "Return No", "Return Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Jc":
                        SW.SWComSearch("select distinct JcNo,FromDate,ToDate from Tbl_JcCalendar", "Jc", "JcNo", "FromDate", this, "", "Jc No", "From Date", "Asc", "ToDate", "To Date", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Main" :
                        string str = "Select DISTINCT c.MainGroup,d.MainGroupName from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c,Tbl_MainGroup d where c.MainGroup=d.MainGroupCode  and  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode  and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtJobCardNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        if (TxtInspNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "b.InspectionNo=" + "'" + TxtInspNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str = str + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (txtSub.Text != "")
                        {
                            str = str + "and" + " " + "c.SubGroup=" + "'" + txtSub.Text + "'";
                        }

                        if (TxtMrnNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "b.ReturnNo=" + "'" + TxtMrnNo.Text + "'";
                        }
                        SW.SWComSearch(str, "Main", "c.MainGroup", "d.MainGroupName", this, "where", "Main Group", "MainGroupName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                     
                        break;


                    case "Sub":
                        string str1 = "Select DISTINCT c.SubGroup,d.SubGroupName from Tbl_MatReturnInspDt a,Tbl_MatReturnInspHd b,Tbl_ItemHd c,tbl_itemSubGroup d where c.SubGroup=d.SubGroupCode and  a.InspectionNo=b.InspectionNo and a.ItemCode=c.ItemCode  and b.AccYear='" + TxtAccountYear.Text + "' and b.LocationCode='" + TxtLocCode.Text + "' and b.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtJobCardNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        if (TxtInspNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "b.InspectionNo=" + "'" + TxtInspNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (txtMain.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.MainGroup=" + "'" + txtMain.Text + "'";
                        }

                        if (TxtMrnNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "b.ReturnNo=" + "'" + TxtMrnNo.Text + "'";
                        }
                        SW.SWComSearch(str1, "Sub", "c.SubGroup", "d.SubGroupName", this, "where", "Sub Group", "Sub Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                     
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

                    case "InspNo":
                        TxtInspNo.Text = FrmView.listvar;
                        break;
                        
                    case "Location":

                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "MRNNo":
                        TxtMrnNo.Text = FrmView.listvar;
                        break;

                    case "Jc":
                        txtJC.Text = FrmView.listvar;
                        TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                        //TxtFrom.Text = FrmView.ListSubVar;
                        //TxtTo.Text = FrmView.ListSubVar1;
                        break;

                    case "Main":
                        txtMain.Text = FrmView.listvar;
                        txtMainGroupName.Text = FrmView.ListSubVar;
                      
                        break;

                    case "Sub":
                        txtSub.Text = FrmView.listvar;
                        txtSubGroupName.Text = FrmView.ListSubVar;
                      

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


        public void LoadReport()
        {
            try
            {
                GrdMatRetInsSum.Rows.Count = 1;

                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                int j = 0;
                dt = BL.SelectMatRetInsSum(TxtLocCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, TxtInspNo.Text, TxtMrnNo.Text,txtMain.Text,txtSub.Text ,TxtFrom.Text,TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess");
                    if (dt.Rows.Count > 0)
                {
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdMatRetInsSum.Rows.Add();
                        GrdMatRetInsSum[i, 1] = dt.Rows[i - 1]["JobCardNo"].ToString();
                        GrdMatRetInsSum[i, 2] = dt.Rows[i - 1]["ProductCode"].ToString();
                        GrdMatRetInsSum[i, 3] = dt.Rows[i - 1]["ProductName"].ToString();
                        GrdMatRetInsSum[i, 4] = dt.Rows[i - 1]["ItemCode"].ToString();
                        GrdMatRetInsSum[i, 5] = dt.Rows[i - 1]["ItemName"].ToString();
                        GrdMatRetInsSum[i, 6] = dt.Rows[i - 1]["UOM"].ToString();
                        GrdMatRetInsSum[i, 7] = dt.Rows[i - 1]["ReturnType"].ToString();
                        GrdMatRetInsSum[i, 8] = dt.Rows[i - 1]["ReturnQty"].ToString();
                        GrdMatRetInsSum[i, 9] = dt.Rows[i - 1]["AcceptQty"].ToString();
                        GrdMatRetInsSum[i, 10] = dt.Rows[i - 1]["RejectQty"].ToString();
                        GrdMatRetInsSum[i, 11] = dt.Rows[i - 1]["ReWorkQty"].ToString();
                        GrdMatRetInsSum[i, 12] = dt.Rows[i - 1]["ReturnParty"].ToString();
                        GrdMatRetInsSum[i, 13] = dt.Rows[i - 1]["Scrap"].ToString();
                        //GrdMatRetInsSum[i, 14] = dt.Rows[i - 1]["(RejectQty/AcceptQty"].ToString();
                        GrdMatRetInsSum[i, 14] = ((Convert.ToDouble(dt.Rows[i - 1]["RejectQty"])) / (Convert.ToDouble(dt.Rows[i - 1]["ReturnQty"])) * 100).ToString("F2");
                        GrdMatRetInsSum[i, 15] = dt.Rows[i - 1]["Reason"].ToString();
                        j++;

                    }


                    SW.SWRowHeaderNocomp(GrdMatRetInsSum);
                    GrdMatRetInsSum.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 8, "ReturnQty");
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 9, "AcceptQty");
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 10, "RejectQty");
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 11, "ReWorkQty");
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 12, "ReturnParty");
                    GrdMatRetInsSum.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Scrap");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            LoadReport();
            Emp1();
        }

        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                if (TxtItemName.Text == "Press F1 For Help")
                {
                    TxtItemName.Text = "";
                    TxtItemName.ForeColor = Color.Black;
                }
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
                if (TxtLocCode.Text == "Press F1 For Help")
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "Press F1 For Help")
                {
                   
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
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
                if (TxtItemName.Text.Length == 0)
                {
                    TxtItemName.Text = "Press F1 For Help";
                    TxtItemName.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void button1_Click(object sender, EventArgs e)
        {
            TxtJobCardNo.Clear();
            TxtInspNo.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtMrnNo.Clear();
            txtJC.Clear();
            txtMain.Clear();
            txtMainGroupName.Clear();
            txtSub.Clear();
            txtSubGroupName.Clear();
            GrdRejStock.Rows.Clear();
            GrdMatRetInsSum.Rows.Count = 1;
            CmbExport.Text = "Excel";
            TxtAccountYear.Text = SW.AccountYear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }           
              TxtLocCode.ForeColor = Color.Gray;
            TxtLocCode.Text = "Press F1 For Help";
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);

            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);

            TxtMrnNo.ForeColor = Color.Gray;
            TxtMrnNo.Text = "Press F1 For Help";
            this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
            this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);

            txtMainGroupName.ForeColor = Color.Gray;
            txtMainGroupName.Text = "Press F1 For Help";
            this.txtMainGroupName.Leave += new System.EventHandler(this.txtMainGroupName_Leave);
            this.txtMainGroupName.Enter += new System.EventHandler(this.txtMainGroupName_Enter);


            txtSubGroupName.ForeColor = Color.Gray;
            txtSubGroupName.Text = "Press F1 For Help";
            this.txtSubGroupName.Leave += new System.EventHandler(this.txtSubGroupName_Leave);
            this.txtSubGroupName.Enter += new System.EventHandler(this.txtSubGroupName_Enter);

            TxtInspNo.ForeColor = Color.Gray;
            TxtInspNo.Text = "Press F1 For Help";
            this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
            this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);

            TxtJobCardNo.ForeColor = Color.Gray;
            TxtJobCardNo.Text = "Press F1 For Help";
            this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
            this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    TxtLocCode.Text = "";
                    TxtLocCode.ForeColor = Color.Black;
                }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar!=(int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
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

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text.Length == 0)
                {
                    TxtLocCode.Text = "Press F1 For Help";
                    TxtLocCode.ForeColor = Color.LightGray;
                }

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
                GrdMatRetInsSum.Rows.Count = 1;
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
                GrdMatRetInsSum.Rows.Count = 1;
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
                    
                    GrdMatRetInsSum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
            }
        }


        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
               
                else
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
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
                if (TxtJobCardNo.Text == "Press F1 For Help")
                {
                    TxtJobCardNo.Text = "";
                    TxtJobCardNo.ForeColor = Color.Black;
                }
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
                if (TxtLocCode.Text == "Press F1 For Help")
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtJobCardNo.Clear();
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
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRet  InsSum");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
                TxtJobCardNo.Clear();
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
                if (TxtJobCardNo.Text.Length == 0)
                {
                    TxtJobCardNo.Text = "Press F1 For Help";
                    TxtJobCardNo.ForeColor = Color.LightGray;
                }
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
                if (TxtLocCode.Text == "Press F1 For Help")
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
                if (TxtMrnNo.Text == "Press F1 For Help")
                {
                    TxtMrnNo.Text = "";
                    TxtMrnNo.ForeColor = Color.Black;
                }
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
                if (TxtLocCode.Text == "Press F1 For Help")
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
                    TxtMrnNo.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "Press F1 For Help")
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
                TxtMrnNo.Clear();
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
                if (TxtMrnNo.Text.Length == 0)
                {
                    TxtMrnNo.Text = "Press F1 For Help";
                    TxtMrnNo.ForeColor = Color.LightGray;
                }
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
                SW.SWRowHeaderNocomp(GrdMatRetInsSum);
                GrdMatRetInsSum.Rows.Count = 1;
                CmbExport.Text = "Excel";
                TxtAccountYear.Visible = false;
                label3.Visible = false;
                lan.Visible = false;
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                GrdMatRetInsSum.Rows.Count = 1;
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
                txtJC.Clear();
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
                txtJC.Clear();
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

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspNo.Text == "Press F1 For Help")
                {
                    TxtInspNo.Text = "";
                    TxtInspNo.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspNo.Text.Length == 0)
                {
                    TxtInspNo.Text = "Press F1 For Help";
                    TxtInspNo.ForeColor = Color.LightGray;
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
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtInspNo.Clear();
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "Press F1 For Help")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtInspNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("Jc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Jc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    txtJC.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "Press F1 For Help")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("Jc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                        e.Handled = true;
                        txtJC.Clear();
                    }
                }
                TxtInspNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_Enter(object sender, EventArgs e)
        {
            try
            {
                lan.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_Leave(object sender, EventArgs e)
        {
            try
            {
                lan.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainGroupName_Enter(object sender, EventArgs e)
        {
            if (txtMainGroupName.Text == "Press F1 For Help")
            {
                txtMainGroupName.Text = "";
                txtMainGroupName.ForeColor = Color.Black;
            }
        }

        private void txtSubGroupName_Enter(object sender, EventArgs e)
        {
            if (txtSubGroupName.Text == "Press F1 For Help")
            {
                txtSubGroupName.Text = "";
                txtSubGroupName.ForeColor = Color.Black;
            }
        }

        private void txtSubGroupName_Leave(object sender, EventArgs e)
        {
            if (txtSubGroupName.Text.Length == 0)
            {
                txtSubGroupName.Text = "Press F1 For Help";
                txtSubGroupName.ForeColor = Color.LightGray;
            }
        }

        private void txtMainGroupName_Leave(object sender, EventArgs e)
        {
            if (txtMainGroupName.Text.Length == 0)
            {
                txtMainGroupName.Text = "Press F1 For Help";
                txtMainGroupName.ForeColor = Color.LightGray;
            }
        }

        private void Emp()
        {
            if (TxtLocCode.Text == "Press F1 For Help")
            {
                TxtLocCode.Text = "";
            }
            if (TxtItemName.Text == "Press F1 For Help")
            {
                TxtItemName.Text = "";
            }
            if (TxtMrnNo.Text == "Press F1 For Help")
            {
                TxtMrnNo.Text = "";
            }
            if (TxtInspNo.Text == "Press F1 For Help")
            {
                TxtInspNo.Text = "";
            }
            if (TxtJobCardNo.Text == "Press F1 For Help")
            {
                TxtJobCardNo.Text = "";
            }
            if (txtSubGroupName.Text == "Press F1 For Help")
            {
                txtSubGroupName.Text = "";
            }
            if (txtMainGroupName.Text == "Press F1 For Help")
            {
                txtMainGroupName.Text = "";
            }

        }

        private void Emp1()
        {
            if (TxtLocCode.Text == "")
            {
                TxtLocCode.ForeColor = Color.Gray;
                TxtLocCode.Text = "Press F1 For Help";
                this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
                this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);

            }
            if (TxtItemName.Text == "")
            {
                TxtItemName.ForeColor = Color.Gray;
                TxtItemName.Text = "Press F1 For Help";
                this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
                this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);

            }
            if (TxtMrnNo.Text == "")
            {
                TxtMrnNo.ForeColor = Color.Gray;
                TxtMrnNo.Text = "Press F1 For Help";
                this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
                this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);
            }

            if (TxtInspNo.Text == "")
            {
                TxtInspNo.ForeColor = Color.Gray;
                TxtInspNo.Text = "Press F1 For Help";
                this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
                this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);
            }
            if (TxtJobCardNo.Text == "")
            {
                TxtJobCardNo.ForeColor = Color.Gray;
                TxtJobCardNo.Text = "Press F1 For Help";
                this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
                this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);
            }
            if (txtSubGroupName.Text == "")
            {
                txtSubGroupName.ForeColor = Color.Gray;
                txtSubGroupName.Text = "Press F1 For Help";
                this.txtSubGroupName.Leave += new System.EventHandler(this.txtSubGroupName_Leave);
                this.txtSubGroupName.Enter += new System.EventHandler(this.txtSubGroupName_Enter);
            }
            if (txtMainGroupName.Text == "")
            {
                txtMainGroupName.ForeColor = Color.Gray;
                txtMainGroupName.Text = "Press F1 For Help";
                this.txtMainGroupName.Leave += new System.EventHandler(this.txtMainGroupName_Leave);
                this.txtMainGroupName.Enter += new System.EventHandler(this.txtMainGroupName_Enter);
            }
        }

        private void txtMainGroupName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Main");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        txtMainGroupName.Clear();
                        txtMain.Clear();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Main");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    txtMain.Clear();
                    txtMainGroupName.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSubGroupName_DoubleClick(object sender, EventArgs e)
        {
           
                 try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                    FrmV.Show(this);


                }
            }
               
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSubGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sub");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        txtSubGroupName.Clear();
                        txtSub.Clear();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
          
        }

        private void txtSubGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "Press F1 For Help")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }

                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Sub");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatRetInsSum");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    txtSub.Clear();
                    txtSubGroupName.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJC_TextChanged(object sender, EventArgs e)
        {
            txtSubGroupName.Clear();
            txtSub.Clear();
            txtMainGroupName.Clear();
            txtMain.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMrnNo.Clear();
            TxtInspNo.Clear();
            TxtJobCardNo.Clear();
            TxtLocCode.ForeColor = Color.Gray;
            TxtLocCode.Text = "Press F1 For Help";
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);

            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Help";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);

            TxtMrnNo.ForeColor = Color.Gray;
            TxtMrnNo.Text = "Press F1 For Help";
            this.TxtMrnNo.Leave += new System.EventHandler(this.TxtMrnNo_Leave);
            this.TxtMrnNo.Enter += new System.EventHandler(this.TxtMrnNo_Enter);

            txtMainGroupName.ForeColor = Color.Gray;
            txtMainGroupName.Text = "Press F1 For Help";
            this.txtMainGroupName.Leave += new System.EventHandler(this.txtMainGroupName_Leave);
            this.txtMainGroupName.Enter += new System.EventHandler(this.txtMainGroupName_Enter);


            txtSubGroupName.ForeColor = Color.Gray;
            txtSubGroupName.Text = "Press F1 For Help";
            this.txtSubGroupName.Leave += new System.EventHandler(this.txtSubGroupName_Leave);
            this.txtSubGroupName.Enter += new System.EventHandler(this.txtSubGroupName_Enter);

            TxtInspNo.ForeColor = Color.Gray;
            TxtInspNo.Text = "Press F1 For Help";
            this.TxtInspNo.Leave += new System.EventHandler(this.TxtInspNo_Leave);
            this.TxtInspNo.Enter += new System.EventHandler(this.TxtInspNo_Enter);

            TxtJobCardNo.ForeColor = Color.Gray;
            TxtJobCardNo.Text = "Press F1 For Help";
            this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
            this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);
          
        }
    }
}



            
      