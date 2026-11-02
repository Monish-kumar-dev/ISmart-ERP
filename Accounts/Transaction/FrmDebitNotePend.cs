using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmDebitNotePend : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String  StrErrorResult;
       // int IntIncNo;
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        DataTable dtDebitDet = new DataTable();
        DataTable DtCost = new DataTable();
       // SqlConnection con;
        double result = 0;

        public FrmDebitNotePend()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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


        private void FrmDebitNotePend_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }
         public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "PndPartyCode":
                        MdlAuto.ReplaceSearch = 1;
                        string str = "select distinct a.PartyCode,a.PartyName from (select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1)";
                        if (TxtPndBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtPndBillNo.Text + "'";
                        }
                        if (TxtPndGRNNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.GrnNo=" + "'" + TxtPndGRNNo.Text + "'";
                        }
                        if (TxtSLocationCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str, "PndPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PndGrnNo":
                        MdlAuto.ReplaceSearch = 1;
                        string str1 = "select distinct a.GrnNo,a.GrnDate from (select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.scGrnDate as GrnDate,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";
                        if (TxtPndBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtPndBillNo.Text + "'";
                        }
                        if (TxtPndPartyCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtPndPartyCode.Text + "'";
                        }
                        if (TxtSLocationCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "PndGrnNo", "a.GrnNo", "a.BillDate", this, "where", "GRN No", "Bill Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PndBillNo":
                        MdlAuto.ReplaceSearch = 1;
                       // string str2 = "select distinct a.BillNo,a.BillDate,a.LocationName from (select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode,a.LocationName from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='2014-2015' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.scGrnDate as GrnDate,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode,f.LocationName from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e,Tbl_Location f where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo)and c.VoucherNo=e.VoucherNo and a.LocationCode=f.LocationCode and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='2014-2015' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity  union select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName  as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode,a.LocationName from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo  and a.AccYear='2014-2015' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1)";
                        string str2 = "select distinct a.BillNo,a.BillDate from (select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.scGrnDate as GrnDate,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";
                        if (TxtPndPartyCode.Text != "Press F1 For Help" || TxtPndPartyCode.Text != "")
                        {
                            str2 = str2 + "and a.PartyCode=" + "'" + TxtPndPartyCode.Text + "'";
                        }
                        if (TxtPndGRNNo.Text != "Press F1 For Help" || TxtPndGRNNo.Text !="")
                        {
                            str2 = str2 + "and a.GrnNo=" + "'" + TxtPndGRNNo.Text + "'";
                        }
                        if (TxtSLocationName.Text != "Press F1 For Help" || TxtSLocationName.Text !="")
                        {
                            str2 = str2 + "and a.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "PndBillNo", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocationCode":
                        MdlAuto.ReplaceSearch = 1;
                        string Sstr = "select distinct a.LocationCode,a.LocationName from (select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode,a.LocationName from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode,f.LocationName from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e,Tbl_Location f where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.LocationCode=f.LocationCode and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode,a.LocationName from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "' and (1=1)";
                        //string Sstr = "select distinct a.LocationCode,a.LocationName from (select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff,a.LocationCode from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff,a.LocationCode from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";
                        if (TxtPndPartyCode.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "a.PartyCode=" + "'" + TxtPndPartyCode.Text + "'";
                        }
                        if (TxtPndGRNNo.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "a.GrnNo=" + "'" + TxtPndGRNNo.Text + "'";
                        }
                        if (TxtPndBillNo.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "a.BillNo=" + "'" + TxtPndBillNo.Text + "'";
                        }
                        SW.SWComSearch(Sstr, "SLocationCode", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    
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
          public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

          case "PndBillNo":
                        TxtPndBillNo.Text = FrmView.listvar;
                        break;

                    case "PndGrnNo":
                        TxtPndGRNNo.Text = FrmView.listvar;
                        break;
                    case "PndPartyCode":
                        TxtPndPartyCode.Text = FrmView.listvar;
                        TxtPndPartyName.Text = FrmView.ListSubVar;
                        break;

                    case "SLocationCode":
                        TxtSLocationCode.Text = FrmView.listvar;
                        TxtSLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "SBillNo":
                        TxtPndBillNo.Text = FrmView.listvar;
                       
                        break;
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

        private void FrmDebitNotePend_FormClosing(object sender, FormClosingEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDebitNotePend_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPndProcess_Click(object sender, EventArgs e)
        {
            Emp();
            LoadGrid(TxtPndPartyCode.Text);
            Emp1();
        }

        private void FillGrid(DataTable DtDisp)
        {
            GrdDebit.Rows = 1;
            //result = 0;
            for (int i = 0; i < DtDisp.Rows.Count; i++)
            {
                GrdDebit.Rows = GrdDebit.Rows + 1;

                GrdDebit[i+1,1] = DtDisp.Rows[i]["PartyCode"].ToString();
                GrdDebit[i + 1, 2] = DtDisp.Rows[i]["PartyName"].ToString();
                GrdDebit[i + 1, 3] = DtDisp.Rows[i]["BillNo"].ToString();
                if (DtDisp.Rows[i]["BillDate"].ToString() != null)
                {
                    GrdDebit[i + 1, 4] = Convert.ToDateTime(DtDisp.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    GrdDebit[i + 1, 4] = "";
                }
                GrdDebit[i + 1, 5] = DtDisp.Rows[i]["MaterialCode"].ToString();
                GrdDebit[i + 1, 6] = SW.SWGet_Name("MaterialName", "Tbl_PurchaseBillGrnDt", "MaterialCode", DtDisp.Rows[i]["MaterialCode"].ToString());
                GrdDebit[i + 1, 7] = DtDisp.Rows[i]["AdvisedQty"].ToString();
                GrdDebit[i + 1, 8] = DtDisp.Rows[i]["ReceivedQty"].ToString();
                GrdDebit[i + 1, 9] = DtDisp.Rows[i]["DiffQty"].ToString();
                GrdDebit[i + 1, 10] = DtDisp.Rows[i]["Rate"].ToString();
                GrdDebit[i + 1, 11] = DtDisp.Rows[i]["DiffRate"].ToString();
                GrdDebit[i + 1, 12] = Convert.ToDouble(DtDisp.Rows[i]["DebitAmt"]).ToString("F2");
                double AccRate = Convert.ToDouble(SW.SWGet_NameTwo("AccRate", "Tbl_PurchaseBillItemsDt", "VoucherNo", DtDisp.Rows[i]["VoucherNo"].ToString(), "MaterialCode", DtDisp.Rows[i]["MaterialCode"].ToString()));
                GrdDebit[i + 1, 13] = AccRate.ToString();
                if (Convert.ToDouble(DtDisp.Rows[i]["DiffQty"]) > 0)
                {
                    GrdDebit[i + 1, 14] =  Convert.ToDouble(Convert.ToDouble(DtDisp.Rows[i]["DiffQty"]) * AccRate).ToString("F2");
                }
                else
                {
                    GrdDebit[i + 1, 14] = Convert.ToDouble(Convert.ToDouble(DtDisp.Rows[i]["ReceivedQty"]) * AccRate).ToString("F2"); 
                }
                GrdDebit[i + 1, 15] = DtDisp.Rows[i]["VoucherNo"].ToString();
                GrdDebit[i + 1, 16] = DtDisp.Rows[i]["GRNNo"].ToString();
                result += Convert.ToDouble(DtDisp.Rows[i]["DebitAmt"]);
            }
             SW.SWRowHeaderNocomp(GrdDebit);
             GrdDebit.Rows = GrdDebit.Rows + 1;
             GrdDebit.set_IsSubtotal(GrdDebit.Rows - 1, true);
             GrdDebit.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 12, "Total");
            //        subtotal();
               
        }

        private void LoadGrid(string strPartyCode)
        {
            try
            {
                DataTable DtDisp = new DataTable();
                DtDisp = BL.SelectDebitNotepending(TxtPndPartyCode.Text, "BtnPndProcess", SW.AccountYear(), TxtSLocationCode.Text, TxtPndGRNNo.Text, TxtPndBillNo.Text, CmbDebitNote.Text);
                GrdDebit.Rows = 1;
                if (DtDisp.Rows.Count > 0)
                {
                    FillGrid(DtDisp);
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
        private void Emp1()
        {
            if (TxtSLocationCode.Text == "")
            {
                TxtSLocationCode.ForeColor = Color.Gray;
                TxtSLocationCode.Text = "Press F1 For Help";
                this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
                this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);

            }
            if (TxtPndPartyName.Text == "")
            {
                TxtPndPartyCode.ForeColor = Color.Gray;
                TxtPndPartyCode.Text = "Press F1 For Help";
                this.TxtPndPartyCode.Leave += new System.EventHandler(this.TxtPndPartyCode_Leave);
                this.TxtPndPartyCode.Enter += new System.EventHandler(this.TxtPndPartyCode_Enter);

            }
            if (TxtPndGRNNo.Text == "")
            {
                TxtPndGRNNo.ForeColor = Color.Gray;
                TxtPndGRNNo.Text = "Press F1 For Help";
                this.TxtPndGRNNo.Leave += new System.EventHandler(this.TxtPndGRNNo_Leave);
                this.TxtPndGRNNo.Enter += new System.EventHandler(this.TxtPndGRNNo_Enter);

            }
            if (TxtPndBillNo.Text == "")
            {
                TxtPndBillNo.ForeColor = Color.Gray;
                TxtPndBillNo.Text = "Press F1 For Help";
                this.TxtPndBillNo.Leave += new System.EventHandler(this.TxtPndBillNo_Leave);
                this.TxtPndBillNo.Enter += new System.EventHandler(this.TxtPndBillNo_Enter);
            }

        }
        private void Emp()
        {
            if (TxtSLocationCode.Text == "Press F1 For Help")
            {
                TxtSLocationCode.Text = "";
            }
            if (TxtPndPartyName.Text == "Press F1 For Help")
            {
                TxtPndPartyName.Text = "";
            }
            if (TxtPndGRNNo.Text == "Press F1 For Help")
            {
                TxtPndGRNNo.Text = "";
            }
            if (TxtPndBillNo.Text == "Press F1 For Help")
            {
                TxtPndBillNo.Text = "";
            }
            if (TxtPndPartyCode.Text == "Press F1 For Help")
            {
                TxtPndPartyCode.Text = "";
            }

        }

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text == "Press F1 For Help")
            {
                TxtSLocationCode.Text = "";
                TxtSLocationCode.ForeColor = Color.Black;
            }
        }

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text.Length == 0)
            {
                TxtSLocationCode.Text = "Press F1 For Help";
                TxtSLocationCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtPndPartyCode_Enter(object sender, EventArgs e)
        {
            if (TxtPndPartyCode.Text == "Press F1 For Help")
            {
                TxtPndPartyCode.Text = "";
                TxtPndPartyCode.ForeColor = Color.Black;
            }
        }

        private void TxtPndPartyCode_Leave(object sender, EventArgs e)
        {
            if (TxtPndPartyCode.Text.Length == 0)
            {
                TxtPndPartyCode.Text = "Press F1 For Help";
                TxtPndPartyCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtPndGRNNo_Enter(object sender, EventArgs e)
        {
            if (TxtPndGRNNo.Text == "Press F1 For Help")
            {
                TxtPndGRNNo.Text = "";
                TxtPndGRNNo.ForeColor = Color.Black;
            }
        }

        private void TxtPndGRNNo_Leave(object sender, EventArgs e)
        {
            if (TxtPndGRNNo.Text.Length == 0)
            {
                TxtPndGRNNo.Text = "Press F1 For Help";
                TxtPndGRNNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtPndBillNo_Enter(object sender, EventArgs e)
        {
            if (TxtPndBillNo.Text == "Press F1 For Help")
            {
                TxtPndBillNo.Text = "";
                TxtPndBillNo.ForeColor = Color.Black;
            }
        }

        private void TxtPndBillNo_Leave(object sender, EventArgs e)
        {
            if (TxtPndBillNo.Text.Length == 0)
            {
                TxtPndBillNo.Text = "Press F1 For Help";
                TxtPndBillNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtPndGRNNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndGrnNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
            FrmV.Show(this);
        }

        private void TxtPndGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndGrnNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtPndGRNNo.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndGrnNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtPndGRNNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndBillNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndBillNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
            FrmV.Show(this);
        }

        private void TxtPndBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtPndBillNo.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtPndBillNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSLocationCode.Clear();
                    TxtSLocationName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSLocationCode.Clear();
                TxtSLocationName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndPartyCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndPartyCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
            FrmV.Show(this);
        }

        private void TxtPndPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtPndPartyCode.Clear();
                    TxtPndPartyName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("PndPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepitNotePending");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtPndPartyCode.Clear();
                TxtPndPartyName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void EnterLeave()
        {
            TxtSLocationCode.ForeColor = Color.Gray;
            TxtSLocationCode.Text = "Press F1 For Help";
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);

            TxtPndPartyCode.ForeColor = Color.Gray;
            TxtPndPartyCode.Text = "Press F1 For Help";
            this.TxtPndPartyCode.Leave += new System.EventHandler(this.TxtPndPartyCode_Leave);
            this.TxtPndPartyCode.Enter += new System.EventHandler(this.TxtPndPartyCode_Enter);

            TxtPndGRNNo.ForeColor = Color.Gray;
            TxtPndGRNNo.Text = "Press F1 For Help";
            this.TxtPndGRNNo.Leave += new System.EventHandler(this.TxtPndGRNNo_Leave);
            this.TxtPndGRNNo.Enter += new System.EventHandler(this.TxtPndGRNNo_Enter);

            TxtPndBillNo.ForeColor = Color.Gray;
            TxtPndBillNo.Text = "Press F1 For Help";
            this.TxtPndBillNo.Leave += new System.EventHandler(this.TxtPndBillNo_Leave);
            this.TxtPndBillNo.Enter += new System.EventHandler(this.TxtPndBillNo_Enter);
        }

        
        private void BtnPndRefresh_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocationName.Clear();
                TxtSLocationCode.Clear();
                TxtPndPartyCode.Clear();
                TxtPndPartyName.Clear();
                TxtPndGRNNo.Clear();
                TxtPndBillNo.Clear();
                GrdDebit.Row = 1;
                CmbDebitNote.SelectedIndex = 0;
                Emp();
                Emp1();
                GrdDebit.Row = 1;
               // EnterLeave();
                if (TxtSLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationName);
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

       

        private void FrmDebitNotePend_Load(object sender, EventArgs e)
        {
            EnterLeave();
            CmbDebitNote.SelectedIndex = 0;
            GrdDebit.Row = 1;
            if (TxtSLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationName);
            }
            TxtSLocationCode.Focus();
        }
        public void subtotal()
        {
            //int Max = GrdPndDebitNote.Rows.Count;
            //GrdPndDebitNote.Rows[Max-1].Cells["DebitAmt"].Value = result;
        }

        private void CmbDebitNote_SelectedIndexChanged(object sender, EventArgs e)
        {
                //GrdPndDebitNote.Rows.Clear();
                //DataTable DtDisp = new DataTable();
                //DtDisp = BL.SelectDebitNotepending("", "BtnPndProcess", SW.AccountYear(), "", "", "","");
                //if (DtDisp.Rows.Count > 0)
                //{
                //    FillGrid(DtDisp);
                //}
     
        }

        private void CmbDebitNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void BtnPndShowAll_Click(object sender, EventArgs e)
        {
            TxtSLocationName.Clear();
            TxtSLocationCode.Clear();
            TxtPndPartyCode.Clear();
            TxtPndPartyName.Clear();
            TxtPndGRNNo.Clear();
            TxtPndBillNo.Clear();
            GrdDebit.Row = 1;
            CmbDebitNote.SelectedIndex = 0;
            Emp();
            LoadGrid(TxtPndPartyCode.Text);
            Emp1();
          
        }
         
         
       

    }
}
