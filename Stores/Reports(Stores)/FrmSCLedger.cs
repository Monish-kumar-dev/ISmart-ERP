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
using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.html;
using iTextSharp.text.html.simpleparser;
using System.IO;
using System.Web.UI;

namespace SWOT_MFG
{
    public partial class FrmSCLedger : Form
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

        public FrmSCLedger()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNoComp(GrdStockLedger);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
               // FillItems();
                TxtSub.Focus();
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    
                    case "ItemCode":
                        SW.SWComSearch("select distinct a.IssueItemCode,b.ItemName,b.CustomerPartNo from ViwScDcDetails a,ViwItemAllDetails b where a.IssueItemCode=b.ItemCode and a.SubContCode='" + txtScCode.Text + "' ", "ItemCode", "a.IssueItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SCCode":
                        SW.SWComSearch("select distinct  SubContCode,SubContName  from ViwScDcDetails", "SCCode", "SubContCode", "SubContName", this, "", "Subcontractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    
                    case "SubGroup":

                        if (TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT SubGroupCode,SubGroupName from viwItemStkRpt where Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "SubGroupCode", "SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select DISTINCT SubGroupCode,SubGroupName from viwItemStkRpt", "SubGroup", "SubGroupCode", "SubGroupName", this, "", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "SubGroup":
                        TxtSupCode.Text = FrmView.listvar;
                        TxtSub.Text = FrmView.ListSubVar;                        
                        break;

                    case "SCCode":
                        txtScCode.Text = FrmView.listvar;
                        txtScName.Text = FrmView.ListSubVar;
                        TxtItemName.Focus();
                        break;
                    
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        txtScName.Focus();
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

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                 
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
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

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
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

                if (CmbRptType.Text == "")
                {
                    MessageBox.Show("Type Should Be Must", SW.strCompanyName);
                    CmbRptType.Focus();
                    return;
                }
                //else if (TxtLocationCode.Text == "")
                //{
                //    MessageBox.Show("Location Code Should Be Must", SW.strCompanyName);
                //    TxtLocationCode.Focus();
                //    return;
                //}
                else if (TxtFrom.Text == "")
                {
                    MessageBox.Show("From Date Should Be Must", SW.strCompanyName);
                    TxtFrom.Focus();
                    return;
                }
                else if (TxtTo.Text == "")
                {
                    MessageBox.Show("To Date Should Be Must", SW.strCompanyName);
                    TxtTo.Focus();
                    return;
                }
                else if (txtScName.Text == "")
                {
                    MessageBox.Show("SubContractor Name Should Be Must", SW.strCompanyName);
                    txtScName.Focus();
                    return;
                }
                if (CmbRptType.Text == "All")
                {
                    ALL();
                    return;
                }

                if (CmbRptType.Text == "Ledger Details" && TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Name Should Be Must", SW.strCompanyName);
                    TxtItemName.Focus();
                    return;
                }

                FillItems();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ALL()
        {
            GrdStockLedger.Rows.Count = 2;
            GrdStockLedger.Rows.Fixed = 2;        
            GrdStockLedger.Cols.Count = 13;
            GrdStockLedger.Rows[0].StyleNew.BackColor = System.Drawing.Color.LightSkyBlue;
            GrdStockLedger.Rows[1].StyleNew.BackColor = System.Drawing.Color.LightSkyBlue;
            for (int i = 1; i < GrdStockLedger.Cols.Count; i++)
            {
                GrdStockLedger[0, i] = "Subcontractor Stock Ledger - " + txtScName.Text;
                GrdStockLedger[1, i] = "Period Of " + TxtFrom.Text + " - " + TxtTo.Text;
            }
            GrdStockLedger.AllowMerging = AllowMergingEnum.RestrictAll;
            GrdStockLedger.Rows[0].AllowMerging = true;
            GrdStockLedger.Rows[1].AllowMerging = true;
            GrdStockLedger.Cols[1].AllowMerging = true;
            GrdStockLedger.Cols[2].AllowMerging = true;
            GrdStockLedger.Cols[3].AllowMerging = true;

            dt = BL.SCLedger("", TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "SCLEDGERNEW", txtScCode.Text, MdlAuto.StrAccYear);
          
            if (dt.Rows.Count > 0)
            {
                LblNoRecordFound.Visible = false;
                string[] arrEmpName, arrEmpName1;
                DataRow[] rows = dt.Select();
                arrEmpName = Array.ConvertAll(rows, row => row["ItemCode"].ToString());
                arrEmpName1 = arrEmpName.Distinct().ToArray();
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();

                double OpenQty = 0.00, IssueQty = 0.00, Receipt = 0.00, balance = 0.00;
              
                for (int i = 0; i < arrEmpName1.Length; i++)
                {
                    var Results1 = from row in dt.AsEnumerable()
                                   where ((row.Field<string>("Transtype") == "Opening") && (row.Field<string>("ItemCode") == arrEmpName1[i]))
                                   select row;
                    var Results2 = from row in dt.AsEnumerable()
                                   where ((row.Field<string>("Transtype") != "Opening") && (row.Field<string>("ItemCode") == arrEmpName1[i]))
                                   orderby row.Field<DateTime>("TransDt") ascending
                                   select row;
                    if (Results1.Any())
                    {
                        Dt1 = Results1.CopyToDataTable();
                    }
                    else
                    {
                        Dt1.Rows.Clear();
                    }
                    if (Results2.Any())
                    {
                        Dt2 = Results2.CopyToDataTable();
                    }
                    else
                    {
                        Dt2.Rows.Clear();
                    }
                    GrdStockLedger.Rows.Add();
                    Header();
                    for (int j = 0; j < Dt1.Rows.Count; j++)
                    {
                        GrdStockLedger.Rows.Add();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = Dt1.Rows[j]["ItemCode"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 2] = Dt1.Rows[j]["CustPartNo"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 3] = Dt1.Rows[j]["ItemName"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 4] = Dt1.Rows[j]["Transtype"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 5] = Dt1.Rows[j]["TransNo"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 6] = Dt1.Rows[j]["TransDt"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 7] = Dt1.Rows[j]["SCDCNo"];
                        GrdStockLedger[GrdStockLedger.Rows.Count-1, 8] = Dt1.Rows[j]["ScDcDate"];
                        if (Convert.ToDouble(Dt1.Rows[j]["OpenQty"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToDouble(Dt1.Rows[j]["OpenQty"]).ToString("0.00");
                        }
                        if (Convert.ToDouble(Dt1.Rows[j]["IssueQty"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToDouble(Dt1.Rows[j]["IssueQty"]).ToString("0.00");
                        }
                        if (Convert.ToDouble(Dt1.Rows[j]["Receipt"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = Convert.ToDouble(Dt1.Rows[j]["Receipt"]).ToString("0.00");
                        }
                        OpenQty += Convert.ToDouble(Dt1.Rows[j]["OpenQty"]);
                        IssueQty += Convert.ToDouble(Dt1.Rows[j]["IssueQty"]);
                        Receipt += Convert.ToDouble(Dt1.Rows[j]["Receipt"]);
                        balance += Convert.ToDouble(Dt1.Rows[j]["OpenQty"]) + Convert.ToDouble(Dt1.Rows[j]["IssueQty"]) - Convert.ToDouble(Dt1.Rows[j]["Receipt"]);

                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = balance.ToString("0.00");


                    }
                    for (int j = 0; j < Dt2.Rows.Count; j++)
                    {
                        GrdStockLedger.Rows.Add();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = Dt2.Rows[j]["ItemCode"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = Dt2.Rows[j]["CustPartNo"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = Dt2.Rows[j]["ItemName"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = Dt2.Rows[j]["Transtype"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = Dt2.Rows[j]["TransNo"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = Dt2.Rows[j]["TransDt"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = Dt2.Rows[j]["DCNO"];
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = Dt2.Rows[j]["DcDate"];
                        if (Convert.ToDouble(Dt2.Rows[j]["OpenQty"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToDouble(Dt2.Rows[j]["OpenQty"]).ToString("0.00");
                        }
                        if (Convert.ToDouble(Dt2.Rows[j]["IssueQty"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToDouble(Dt2.Rows[j]["IssueQty"]).ToString("0.00");
                        }
                        if (Convert.ToDouble(Dt2.Rows[j]["Receipt"]) > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = Convert.ToDouble(Dt2.Rows[j]["Receipt"]).ToString("0.00");
                        }
                        balance += Convert.ToDouble(Dt2.Rows[j]["OpenQty"]) + Convert.ToDouble(Dt2.Rows[j]["IssueQty"]) - Convert.ToDouble(Dt2.Rows[j]["Receipt"]);

                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = balance.ToString("0.00");
                        OpenQty += Convert.ToDouble(Dt2.Rows[j]["OpenQty"]);
                        IssueQty += Convert.ToDouble(Dt2.Rows[j]["IssueQty"]);
                        Receipt += Convert.ToDouble(Dt2.Rows[j]["Receipt"]);
                    }
                    GrdStockLedger.Rows.Add();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = OpenQty.ToString("0.00");
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = IssueQty.ToString("0.00");
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = Receipt.ToString("0.00");
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = balance.ToString("0.00");
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = "Closing Stock";
                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.Font = new System.Drawing.Font("Arial", 10, FontStyle.Bold);
                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LimeGreen;
                    OpenQty = IssueQty = Receipt = balance = 0.00;
                }



                SW.SWRowHeaderNocomp(GrdStockLedger);
                GrdStockLedger.AutoSizeCols();
            }
        }

        private void Header()
        {
            GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.Font=  new System.Drawing.Font("Arial", 10, FontStyle.Bold);
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = "Part No";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = "Cust.Part No";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = "Part Name";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "Type";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = "DOC No";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = "DOC Date";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = "SC DC No";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = "SC DC Date";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "Opening Qty";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = "Issue Qty";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = "Receipt Qty";
            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "Balance Qty";
            GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.Goldenrod;
        }

        private void FillItems()
        {
            GrdStockLedger.Rows.Count = 1;
            GrdStockLedger.Rows.Fixed = 1;
            dt.Rows.Clear();
            if (CmbRptType.Text == "Ledger Details")
            {
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Name Should Be Must", SW.strCompanyName);
                    return;
                }

                //if (TxtLocationCode.Text != "" && TxtItemCode.Text != "")
                //{
                    GrdStockLedger.Cols.Count = 17;
                    //dt = BL.SCLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "BetweenDates", txtScCode.Text,MdlAuto.StrAccYear);
                    dt = BL.SCLedger("", TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "BetweenDates", txtScCode.Text, MdlAuto.StrAccYear);

                    //GrdStockLedger.DataSource = dt;
                    GrdStockLedger[0, 1] = "Location Code";
                    GrdStockLedger[0, 2] = "Trans. Type";
                    GrdStockLedger[0, 3] = "Voucher";
                    GrdStockLedger[0, 4] = "Trans. No";
                    GrdStockLedger[0, 5] = "Trans. Date";
                    GrdStockLedger[0, 6] = "Issue No"; 
                    GrdStockLedger[0, 7] = "DC NO";
                    GrdStockLedger[0, 8] = "Item Code";
                    GrdStockLedger[0, 9] = "Customer Part No";
                    GrdStockLedger[0, 10] = "Item Name";
                    GrdStockLedger[0, 11] = "UOM";
                    GrdStockLedger[0, 12] = "Opening Qty";
                    GrdStockLedger[0, 13] = "Inward Qty";
                    GrdStockLedger[0, 14] = "Outward Qty";
                    GrdStockLedger[0, 15] = "Closing Qty";
                    GrdStockLedger[0, 16] = "Stock Value";

                    GrdStockLedger.Cols[12].Visible = false;
                    GrdStockLedger.Cols[2].Visible = true;
                    GrdStockLedger.Cols[3].Visible = true;
                    GrdStockLedger.Cols[4].Visible = true;
                    GrdStockLedger.Cols[5].Visible = true;
                    GrdStockLedger.Cols[6].Visible = true;

                    GrdStockLedger.Cols[16].Visible = false;

                    CellStyle cs = GrdStockLedger.Styles.Add("First");
                    cs.Font = new System.Drawing.Font(GrdStockLedger.Font, FontStyle.Bold);
                    GrdStockLedger.Rows[0].Style = cs;
                    GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    if (dt.Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdStockLedger.Rows.Add();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["Transtype"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["VoucherType"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = dt.Rows[i]["TransNo"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = Convert.ToDateTime(dt.Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["GrnNo"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["DCNO"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = dt.Rows[i]["ItemCode"].ToString();
                            //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = dt.Rows[i]["CustomerPartNo"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = SW.SWGet_Name("uom", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            if (Convert.ToDouble(dt.Rows[i]["OPENQTY"]) > 0)
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = dt.Rows[i]["OPENQTY"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 15] = dt.Rows[i]["OPENQTY"].ToString();
                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LightSeaGreen;
                            }
                            else
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
                            }
                            if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] == "")
                            {
                                if (Convert.ToDouble(dt.Rows[i]["INQTY"]) > 0)
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = dt.Rows[i]["INQTY"].ToString();
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 15] = Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 15]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]);
                                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LightGreen;
                                }
                                else
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
                                }
                            }

                             //Check if the cell is empty

                            //if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] == "")
                            //{
                            //    double inQty;
                            //    if (double.TryParse(dt.Rows[i]["INQTY"].ToString(), out inQty))
                            //    {
                            //       if (inQty > 0)
                            //        {
                            //            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = inQty.ToString();

                            //            double previousBalance, currentBalance;

                            //            if (double.TryParse(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14].ToString(), out previousBalance))
                            //            {
                            //                currentBalance = previousBalance + inQty;
                            //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = currentBalance.ToString();
                            //                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LightGreen;
                            //            }
                            //            else
                            //            {
                            //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = inQty.ToString();
                            //                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LightGreen;
                            //            }
                            //        }
                            //        else
                            //        {
                            //            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                            //        }
                            //    }
                            //    else
                            //    {
                                   
                            //        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                            //    }
                            //}




                            if (Convert.ToDouble(dt.Rows[i]["OUTQTY"]) > 0)
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = dt.Rows[i]["OUTQTY"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 15] =  Math.Round((Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 15]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14])),2);
                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = System.Drawing.Color.LightCyan;
                            }
                            else
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = "";
                            }

                        }
                        SW.SWRowHeaderNoComp(GrdStockLedger);
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Opening Qty");
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "In Qty");
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Out Qty");
                        //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";

                       // double STkQty = (Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString())) - Convert.ToDouble((GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]).ToString());

                        double STkQty = Math.Round((Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13].ToString())) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14].ToString()),2);
                        //GrdStockLedger.Rows.Add();
                        //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "CLOSING QUANTITY";
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 15] = STkQty;
                        GrdStockLedger.AutoSizeCols();
                    //}
                }
            }
            else if(CmbRptType.Text == "Cummulative")
            {
                GrdStockLedger.Cols.Count = 16;
                DataTable OpenQty = new DataTable();
                DataTable InQty = new DataTable();
                DataTable OutQty = new DataTable();
                DataTable Rate = new DataTable();



                dt = BL.SCLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", txtScCode.Text, MdlAuto.StrAccYear);
                Rate = BL.SCLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate","", MdlAuto.StrAccYear);
                dt = BL.SCLedger("", TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", txtScCode.Text, MdlAuto.StrAccYear);
                Rate = BL.SCLedger("", TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate", "", MdlAuto.StrAccYear);
                //GrdStockLedger.DataSource = dt;
                GrdStockLedger[0, 1] = "Trans. Type";
                GrdStockLedger.Cols[1].Visible = false;
                GrdStockLedger.Cols[2].Visible = false;
                GrdStockLedger.Cols[3].Visible = false;
                GrdStockLedger.Cols[4].Visible = false;
                GrdStockLedger.Cols[5].Visible = false;
                GrdStockLedger.Cols[8].Visible = true;
                GrdStockLedger.Cols[13].Visible = true;
                GrdStockLedger.Cols[15].Visible = true;
                GrdStockLedger.Cols[14].Visible = true;
                
                GrdStockLedger[0, 6] = "Item Code";
                GrdStockLedger[0, 7] = "Customer PartNo";
                GrdStockLedger[0, 8] = "Item Name";
                GrdStockLedger[0, 9] = "Item Name";
                GrdStockLedger[0, 10] = "Opening Qty";
                GrdStockLedger[0, 11] = "Inward Qty";
                GrdStockLedger[0, 12] = "Outward Qty";
                GrdStockLedger[0, 13] = "Closing Qty";
                GrdStockLedger[0, 14] = "Rate";
                GrdStockLedger[0, 15] = "Amount";
                CellStyle cs = GrdStockLedger.Styles.Add("First");
                cs.Font = new System.Drawing.Font(GrdStockLedger.Font, FontStyle.Bold);
                GrdStockLedger.Rows[0].Style = cs;
                GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                if (dt.Rows.Count > 0)
                {

                    LblNoRecordFound.Visible = false;
                    string UOM = "";
                    double Weight = 0.00;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdStockLedger.Rows.Add();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                        //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["CustomerPartNo"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = SW.SWGet_Name("uom", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = dt.Rows[i]["OPENQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = dt.Rows[i]["INQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = dt.Rows[i]["OUTQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = dt.Rows[i]["CLOSEQTY"].ToString();
                        var Results = from row in Rate.AsEnumerable()
                                      where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }

                        if (Found.Rows.Count > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Found.Rows[0]["Rate"];
                            UOM = Convert.ToString(Found.Rows[0]["PurchaseUom"]);
                            if (Convert.ToString(Found.Rows[0]["WeightQty"]) != "")
                            {
                                Weight = Convert.ToDouble(Found.Rows[0]["WeightQty"]);
                            }
                            else
                            {
                                Weight = 0.00;
                            }
                        }
                        else
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = "0.00";
                            UOM = "";
                            Weight = 0.00;
                        }
                        //if (UOM.ToUpper().Trim() == "KGS" || UOM.ToUpper().Trim() == "KG")
                        //{
                        //    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Weight * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
                        //}
                        //else
                        //{
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 15] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14])  * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]), 2);
                        //}
                    }

                    SW.SWRowHeaderNoComp(GrdStockLedger);
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 10, "Opening Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "In Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Out Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Closing Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Rate");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 15, "Amount");
                    //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Stock Value");
                    GrdStockLedger.AutoSizeCols();
                }
            }
            else
            {
                LblNoRecordFound.Visible = true;
            }
        }

        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (txtScName.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Subcontractor Name ", SW.strCompanyName);
                    txtScName.Focus();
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (txtScName.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Subcontractor Name ", SW.strCompanyName);
                        txtScName.Focus();
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

                e.Handled = true;
                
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

                    if (txtScName.Text != "")
                    {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                    FrmV.Show(this);
                    e.Handled = true;
               
                    }
                    else
                    {
                    MessageBox.Show("Select Subcontractor Name ", SW.strCompanyName);
                    txtScName.Focus();
                    }
                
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
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            CmbRptType.SelectedIndex = -1;
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSub.Clear();
            TxtSupCode.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //FillItems();
            TxtSub.Focus();
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }

            GrdStockLedger.Rows.Count = 1;
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdStockLedger.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        
        private void TxtSubName_TextChanged(object sender, EventArgs e)
        {
             
        }
        
        private void TxtSub_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_Enter(object sender, EventArgs e)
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

        private void TxtSub_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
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

        private void TxtSub_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "" && TxtTo.Text != "")
                {
                    //if (SW.SWValidateDateNew(TxtFrom.Text) == false)
                    //{
                    //    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //}
                   //FillItems();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "" && TxtTo.Text != "")
                {
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                    //{
                    //    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //}
                    //FillItems();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                //{
                //    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //}
                TxtTo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDateNew(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDateNew(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
            {
               // TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }   

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            {
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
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

        private void TxtLocationName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_TextChanged(object sender, EventArgs e)
        {
           // FillItems();
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "" && TxtTo.Text != "")
            {
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                //{
                //    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //}
               // FillItems();
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "" && TxtTo.Text != "")
            {
                //if (SW.SWValidateDateNew(TxtFrom.Text) == false)
                //{
                //    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //}
              
            }
        }

        private void CmbRptType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbRptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRptType.Text == "Ledger Details")
            {
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtItemName.Clear();
                TxtItemCode.Clear();
                txtScCode.Clear();
                txtScName.Clear();
            }
            else
            {
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtItemName.Clear();
                TxtItemCode.Clear();
                txtScCode.Clear();
                txtScName.Clear();
            }
            //FillItems();
        }

        private void txtScName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtScName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtScName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SCCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCLedger");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {

            StringBuilder HS1 = new StringBuilder();
            HS1.Append( "	<html xmlns='http://www.w3.org/1999/xhtml'>	");
            HS1.Append("	<head>	<style>table, th, td {border: 1px solid black; border-collapse: collapse; font: 8px arial, sans-serif;}</style>");
            HS1.Append("	</head>");
            HS1.Append("<table border='1' width='100%'><tr style='background-color:LightSkyBlue;'>");
            HS1.Append("<th style='text-align:center;' colspan='12'>Subcontractor Stock Ledger - " + txtScName.Text + "</th>");
            HS1.Append("</tr>");
            HS1.Append("<tr style='background-color:LightSkyBlue;'>");
            HS1.Append("<th style='text-align:center; ' colspan='12'>Period Of " + TxtFrom.Text + " - " + TxtTo.Text + "</th>");
            HS1.Append("</tr>");
            for (int i = 2; i < GrdStockLedger.Rows.Count; i++)
            {
                if (Convert.ToString(GrdStockLedger[i, 1]) == "Part No")
                {
                    HS1.Append("<tr style='background-color:Goldenrod'>");
                }
                else if (Convert.ToString(GrdStockLedger[i, 1]) == "")
                {
                    HS1.Append("<tr style='background-color:LimeGreen'>");
                }
                else
                {
                    HS1.Append("<tr>");
                }
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 1]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 2]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 3]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 4]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 5]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 6]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 7]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 8]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 9]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 10]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 11]) + "</td>");
                HS1.Append("<td>" + Convert.ToString(GrdStockLedger[i, 12]) + "</td>");
                HS1.Append("</tr>");
            }
            HS1.Append("</table>");
            HS1.Append("</head>");
            HS1.Append("</html>");


            var htmlContent = HS1.ToString();
            var htmlToPdf = new NReco.PdfGenerator.HtmlToPdfConverter();
            var pdfBytes = htmlToPdf.GeneratePdf(htmlContent);

            string date = DateTime.Now.ToString().Trim().Replace("/", "");
            string FN = "\\SCLedger" + date.Replace(" ", "").Replace(":", "") + ".pdf";
            string foName = Environment.GetFolderPath(Environment.SpecialFolder.Desktop).ToString();

            iTextSharp.text.Document document = new iTextSharp.text.Document(PageSize.A4,10, 10, 10, 10);
            document.NewPage();

            bool exists = System.IO.Directory.Exists(foName);

            foName = foName + FN;
            System.IO.File.WriteAllBytes(foName, pdfBytes);
            System.IO.FileInfo file = new System.IO.FileInfo(foName);
            if (file.Exists)
            {
                System.Diagnostics.Process.Start(foName);
                //Response.Clear();
                //Response.AddHeader("Content-Disposition", "attachment; filename=" + file.Name);
                //Response.AddHeader("Content-Length", file.Length.ToString());
                //Response.ContentType = "application/octet-stream";
                //Response.WriteFile(strfileLoc);
                //Response.End();
            }
        }
     
    }
}



            
      