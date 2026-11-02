using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Microsoft.VisualBasic;
using System.IO;
using System.Data.SqlClient;
using System.Security;
using System.Security.Cryptography;
using System.Windows.Forms.PropertyGridInternal;
using System.Text.RegularExpressions;
using VB = Microsoft.VisualBasic;

namespace SWOT_MFG
{
    public partial class FrmGenMatIss : Form
    {
        int _intIncNo;
        Double StkQty,OldQty;
        String ErrorResult, StrAction;        
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        public FrmGenMatIss()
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

        private void StockUpdate(String StkFlag)
        {
            try
            {
                string MatCode = null;
                Double SumQty, PndQty;                
                int j=0;
                SqlConnection Sqlcon = SW.SwotConnection();
                String Qry = null;                               
                if (StkFlag == "-")
                {                      
                    for (int i = 0; i < GrdGenMatIss.RowCount; i++)
                    {
                        MatCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value).ToString();
                        SumQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                        PndQty = 0;
                        if (SumQty > 0)
                        {
                            DataSet DS = new DataSet();
                            Qry = "Select * from Tbl_ItemStock where ItemCode='" + MatCode + "' and Round(Qty,0)>0 order by Grn_No";
                            SqlDataAdapter SDA = new SqlDataAdapter(Qry, Sqlcon);
                            SDA.Fill(DS, "Tbl_ItemStock");
                            if (DS.Tables[0].Rows.Count > 0 && SumQty > 0)
                            {                           
                                if (SumQty > 0)
                                {
                                    if (SumQty > Convert.ToDouble(DS.Tables[0].Rows[j]["Qty"]))
                                    {
                                        PndQty = SumQty - Convert.ToDouble(DS.Tables[0].Rows[j]["Qty"]);
                                    }
                                    else
                                    {
                                        PndQty = 0;
                                    }
                                    Qry = "Update Tbl_ItemStock Set Qty=Qty- " + Convert.ToDouble(SumQty - PndQty) + "  where ItemCode='" + MatCode + "' and GrnNo='" + DS.Tables[0].Rows[j]["GrnNo"] + "' ";
                                    SDA = new SqlDataAdapter(Qry, Sqlcon);
                                    Qry = "Insert into Tbl_ItemStockTrans(TransNo,TransDate,GrnNo,ItemCode,Quantity,UOM,TransFlag,TransType)Values('" + TxtIssueNo.Text + "/" + TxtAccYear.Text + "','" + TxtIssueDate.Text + "','" + Convert.ToString(DS.Tables[0].Rows[j]["GrnNo"]) + "','" + DS.Tables[0].Rows[j]["ItemCode"] + "','" + Convert.ToDouble(SumQty - PndQty) + ",'" + DS.Tables[0].Rows[j]["UOM"] + "','OUT','GENISS'";
                                    SDA = new SqlDataAdapter(Qry, Sqlcon);                                   
                                    SumQty = PndQty;                                   
                                }                                
                            }                           
                        }
                    }
                }
                else if (StkFlag == "+")
                {
                    DataSet DS = new DataSet();
                    Qry = "Select * from Tbl_ItemStockTrans where TransNo='" + TxtIssueNo.Text + "/" + TxtAccYear.Text + "'  and TransType='GENISS' ";
                    SqlDataAdapter SDA = new SqlDataAdapter(Qry, Sqlcon);
                    SDA.Fill(DS, "Tbl_ItemStockTrans");

                    if (DS.Tables[0].Rows.Count > 0 && j + 1 <= DS.Tables[0].Rows.Count)
                    {
                        Qry = "Update Tbl_ItemStock Set Qty=Qty + " + Convert.ToDouble(DS.Tables[0].Rows[j]["Qty"]) + "  where ItemCode='" + Convert.ToString(DS.Tables[0].Rows[j]["ItemCode"]) + "' and GrnNo='" + Convert.ToString(DS.Tables[0].Rows[j]["GrnNo"]) + "'";
                        SDA = new SqlDataAdapter(Qry, Sqlcon);                                               
                    }
                    Qry = "Delete From Tbl_ItemStockTrans where TransNo='" + TxtIssueNo.Text + "/" + TxtAccYear.Text + "' and FlagType='GENISS'";
                    SDA = new SqlDataAdapter(Qry, Sqlcon);                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private Double ChkStock(String MatCode)
        {            
            SqlConnection con;
            String qry = null;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            if (CmpReqType.Text != "")
            {
                if (CmpReqType.Text == "Rework")
                {
                    qry = "Select Sum(Qty)as Quantity From Tbl_ReWorkStock where LocationCode='" + TxtLocationCode.Text + "' and  PartCode='" + MatCode + "' and Qty>0 ";
                }
                else if (CmpReqType.Text == "ReturnToParty")
                {
                    qry = "Select Sum(Qty)as Quantity From Tbl_PartyReturnStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Qty>0 ";
                }
                else if (CmpReqType.Text == "Scrap")
                {
                    qry = "Select Sum(Qty)as Quantity From tbl_scrapstock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Qty>0 ";
                }
                else 
                {
                    qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Quantity>0 ";
                }
            }
            else
            {
                qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Quantity>0 ";
            }
            //qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Round(Quantity,0)>0 ";
            SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
            if (CmpReqType.Text != "")
            {
                if (CmpReqType.Text == "Rework")
                {
                    SDA.Fill(DS, "Tbl_ReWorkStock");
                }
                else if (CmpReqType.Text == "ReturnToParty")
                {
                    SDA.Fill(DS, "Tbl_PartyReturnStock");
                }
                else if (CmpReqType.Text == "Scrap")
                {
                    SDA.Fill(DS, "tbl_scrapstock");
                }
                else
                {
                    SDA.Fill(DS, "Tbl_ItemStock");
                }
            }
            else
            {
                SDA.Fill(DS, "Tbl_ItemStock");
            }
            if (DS.Tables[0].Rows.Count>0)
            {
                if (DS.Tables[0].Rows[0]["Quantity"] == DBNull.Value)
                {
                    StkQty = 0;
                }
                else
                {
                    StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Quantity"].ToString());
                }
            }            
            return StkQty;
        }

        private bool ChkEmpty()
        {
            bool Res;
            Res = true;
            for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value) > 0)
                {
                    Res = true;
                }

                else
                {
                    Res = false;
                    goto RetVal;
                }
            }
        RetVal:
            return Res;
        }
       
        private void FrmGenMatIss_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "General Issue");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                LblHelp.Visible = false;
                SW.SWGridColor(GrdGenMatIss);
                SW.SWGridColor(GrdOperation);
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;
                GrdGenMatIss.Enabled = true;
                SW.SWRowHeaderNo(GrdGenMatIss);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWFormButtonStatus(this, "");
              //  FillGrid();
                TxtLocationCode.Focus();
                TxtIssue.Text = MdlAuto.StrUserName;
                CodeGen();
            }
            catch (Exception Ex)
            {               
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        
        private void FrmGenMatIss_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";               
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                    //StockUpdate("-");                    
                }
                else if(StrAction =="Update")
                {
                    //StockUpdate("+");
                    FlagType = "Update";
                    InsertTable(FlagType);
                    //StockUpdate("-");
                }             
            }
            catch (Exception Ex)
            {               
                MessageBox.Show(Ex.Message.ToString());
            }
        }
      
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //_intIncNo = SW.SWGetMaxCode("Tbl_GenMatIssHd", "Inc_No", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, ""); 
                _intIncNo = SW.SWGetMaxCode("Tbl_GenMatIssHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text ="GNI"+ Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtIssueDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                if (SW.SWValidateDate(Convert.ToDateTime(TxtIssueDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtIssueDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }


              
            }
        }



        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_GenMatIssHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text = "GNI" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                
            }
        }


        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtIssueNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("IssueNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("IssQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["IssueNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value);
                DRow["ReqQty"] = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                DRow["IssQty"] = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                DRow["UOM"] = Convert.ToString(GrdGenMatIss.Rows[i].Cells[7].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.GenMatIssue(Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text), TxtIssueDate.Text, _intIncNo, TxtAccYear.Text, TxtReqNo.Text, TxtReqDate.Text, TxtRemarks.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),FlagType, DtAllocate,TxtLocationCode.Text,TxtDepart.Text,TxtIssue.Text,TxtRec.Text,CmpReqType.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error")
            {
               // MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                MessageBox.Show("Issue No" + " " + TxtIssueNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                
                DtData.Rows.Clear();
                GrdGenMatIss.Rows.Clear();

                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GenIssMat.rpt", ("({Tbl_GenMatIssHd.IssueNo} = '") + Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text) + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "General Issue");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtIssue.Text = MdlAuto.StrUserName;
                CmbType.Enabled = true;
                CmpReqType.Enabled = true;
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
                             
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "IssueNo":
                        if (txtItemCode.Text != "")
                        {
                            SW.SWComSearch("select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.Department,b.ItemCode,c.ItemName from tbl_GenMatIssHd a, Tbl_GenMatIssdt b,Viwitemdetails c where  a.issueNo=b.issueNo and b.ItemCode=c.ItemCode and b.ItemCode= '" + txtItemCode.Text + "' ", "IssueNo", "IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "RequestNo", "Request No", "Department", "Department Name", "b.ItemCode", "Item Code", "c.ItemName ", "Item Name", "", "", "", 0, "");
                        }
                        else
                        {
                        SW.SWComSearch("select distinct IssueNo,IssueDate,RequestNo,Department from tbl_GenMatIssHd where  AccYear='" + MdlAuto.StrAccYear + "'  ", "IssueNo", "IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "RequestNo", "Request No", "Department", "Department Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ItemCode":
                        if (TxtSIssNo.Text != "")
                        {
                            SW.SWComSearch("select distinct a.ItemCode,b.ItemName from tbl_GenMatIssDt a,Viwitemdetails b where a.ItemCode=B.ItemCode and a.IssueNo= '" + TxtSIssNo.Text + "'  ", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {

                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from tbl_GenMatIssDt a,Viwitemdetails b where a.ItemCode=B.ItemCode  ", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                  
                    case "MatView":
                        if (CmbType.Text == "Quality")
                        {
                            if (CmpReqType.Text == "Rework")
                            {
                                SW.SWComSearch("select distinct a.RequestNo,a.RequestDate,b.DepartmentCode,c.DepartmentName,b.ReqType  from viwGMStockReqPending a,Tbl_GenMatReqHd b,Tbl_DepartmentMaster c where  a.RequestNo=b.RequestNo and a.StockType='Rework' and b.DepartmentCode=c.DepartmentCode and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.ReqType", "Type", "", "", "", "", "", 0, "");
                            }
                            else if (CmpReqType.Text == "ReturnToParty")
                            {
                                SW.SWComSearch("select distinct a.RequestNo,a.RequestDate,b.DepartmentCode,c.DepartmentName,b.ReqType  from viwGMStockReqPending a,Tbl_GenMatReqHd b,Tbl_DepartmentMaster c where  a.RequestNo=b.RequestNo and a.StockType='ReturnToParty' and b.DepartmentCode=c.DepartmentCode and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.ReqType", "Type", "", "", "", "", "", 0, "");
                            }
                            else if (CmpReqType.Text == "Scrap")
                            {
                                SW.SWComSearch("select distinct a.RequestNo,a.RequestDate,b.DepartmentCode,c.DepartmentName,b.ReqType  from viwGMStockReqPending a,Tbl_GenMatReqHd b,Tbl_DepartmentMaster c where  a.RequestNo=b.RequestNo and a.StockType='Scrap' and b.DepartmentCode=c.DepartmentCode and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.ReqType", "Type", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                //SW.SWComSearch("select distinct  a.RequestNo,a.RequestDate,d.DepartmentName,b.DepartmentCode, a.ItemCode,a.Qty,c.ItemName from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,Tbl_ItemHd c,Tbl_DepartmentMaster d where a.ItemCode=c.ItemCode and a.LocationCode=b.LocationCode and b.DepartmentCode=d.DepartmentCode and a.LocationCode='" + TxtLocationCode.Text + "'", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "d.DepartmentName", "Department Name", "b.DepartmentCode", "Department Name", "a.ItemCode", "Item Code", "a.Qty", "Request Quanity", "c.ItemName", "Item Name", "", 0, "");
                                SW.SWComSearch("select distinct a.RequestNo,a.RequestDate,b.DepartmentCode,c.DepartmentName,b.ReqType  from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,Tbl_DepartmentMaster c where  a.RequestNo=b.RequestNo and b.DepartmentCode=c.DepartmentCode  and b.ReqType='Quality' and b.StockType='MainStore'  and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.ReqType", "Type", "", "", "", "", "", 0, "");
                            }
                        }

                        else
                        {
                            SW.SWComSearch("select distinct a.RequestNo,a.RequestDate,b.DepartmentCode,c.DepartmentName,b.ReqType  from ViwGMReqIssPnd a,Tbl_GenMatReqHd b,Tbl_DepartmentMaster c where  a.RequestNo=b.RequestNo and b.DepartmentCode=c.DepartmentCode and b.ReqType='General' and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.ReqType", "Type", "", "", "", "", "", 0, "");
                        }
                        break;


                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Issue":
                   
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Issue", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
       
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MatView":
                    TxtReqNo.Text = FrmView.listvar;
                    TxtReqDate.Text =Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    TxtDepart.Text = SW.SWGet_Name("DepartmentCode", "Tbl_GenMatReqHd", "RequestNo", FrmView.listvar);
                    txtDepartmentName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepart.Text);
                    CmbType.Text = FrmView.ListSubVar3;
                    DataTable dt = new DataTable();
                    dt = BL.GenMatIssueSelect(FrmView.listvar);
                    if (dt.Rows.Count > 0)
                    {
                        GrdGenMatIss.Rows.Clear();
                        int RowCount;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdGenMatIss.Rows.Add();
                            RowCount = GrdGenMatIss.RowCount;
                            
                            GrdGenMatIss.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                            GrdGenMatIss.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GrdGenMatIss.Rows[i].Cells[4].Value = dt.Rows[i]["Qty"].ToString();
                            if (CmpReqType.Text != "")
                            {
                                if (CmpReqType.Text == "Rework")
                                {
                                    GrdGenMatIss.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_ReWorkStock", "LocationCode", TxtLocationCode.Text, "PartCode", dt.Rows[i]["ItemCode"].ToString());
                                }
                                else if (CmpReqType.Text == "ReturnToParty")
                                {
                                    GrdGenMatIss.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_PartyReturnStock", "LocationCode", TxtLocationCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                }
                                else if (CmpReqType.Text == "Scrap")
                                {
                                    GrdGenMatIss.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_ScrapStock", "LocationCode", TxtLocationCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                }
                                else
                                {
                                    GrdGenMatIss.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                }
                            }
                            else
                            {
                                GrdGenMatIss.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            }
                            GrdGenMatIss.Rows[i].Cells[7].Value = dt.Rows[i]["Uom"].ToString();
                        }
                    }
                    GrdGenMatIss.Rows[0].Cells[6].Selected = true;
                    GrdGenMatIss.CurrentCell = GrdGenMatIss.Rows[0].Cells[6];
                    GrdGenMatIss.Focus();
                    break;

                case "IssueNo":                    
                    TxtSIssNo.Text = FrmView.listvar;
                    break;
                case "ItemCode":
                    txtItemCode.Text = FrmView.listvar;
                    break;

                case "Employee":
                    TxtRec.Text = FrmView.ListSubVar;
                    break;

                case "Issue":
                    TxtIssue.Text = FrmView.ListSubVar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;      
            }
        }

        //Display Header Table
        public void DisplayHeaderTable(String Issueno, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectGenMatIssue(Issueno, "SelectHd","");               
                if(DS.Tables[0].Rows.Count>0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["IssueDate"]) == "")
                    {
                        TxtIssueDate.Text = "";
                    }
                    else
                    {
                        TxtIssueDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["IssueDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    TxtReqNo.Text = DS.Tables[0].Rows[0]["RequestNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["RequestDate"]) == "")
                    {
                        TxtReqDate.Text = "";
                    }
                    else
                    {
                        TxtReqDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["RequestDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    TxtDepart.Text = DS.Tables[0].Rows[0]["Department"].ToString();
                    txtDepartmentName.Text = SW.SWGetTblFld("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepart.Text, "", "", "", "");
                    TxtIssue.Text = DS.Tables[0].Rows[0]["IssueBy"].ToString();
                    TxtRec.Text = DS.Tables[0].Rows[0]["ReceivedBy"].ToString();
                    CmpReqType.Text = DS.Tables[0].Rows[0]["StockType"].ToString();
                    CmbType.Text = SW.SWGet_Name("Reqtype", "Tbl_GenMatReqHd", "RequestNo", TxtReqNo.Text);
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayDtTable(String IssueNo, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectGenMatIssue(IssueNo, "SelectDt",""); 
                int row=DS.Tables[0].Rows.Count;
                if (row>0)
                {
                    for(int i=0;i<row;i++)
                    {
                        GrdGenMatIss.Rows.Add();                       
                        GrdGenMatIss.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdGenMatIss.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        if (Convert.ToString(GrdGenMatIss.Rows[i].Cells[3].Value) == "")
                        {
                            GrdGenMatIss.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString().Substring(0, 12), "", "", "", "");
                        }
                        GrdGenMatIss.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ReqQty"].ToString();
                        double OldQty, StkQty;
                        OldQty = 0.00; StkQty = 0.00;
                        OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", ""));
                        if (CmpReqType.Text != "")
                        {
                            if (CmpReqType.Text == "Rework")
                            {
                                StkQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ReWorkStock", "LocationCode", TxtLocationCode.Text, "PartCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                                GrdGenMatIss.Rows[i].Cells[5].Value = OldQty + StkQty;
                            }
                            else if (CmpReqType.Text == "ReturnToParty")
                            {
                                StkQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_PartyReturnStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                                GrdGenMatIss.Rows[i].Cells[5].Value = OldQty + StkQty;
                            }
                            else if (CmpReqType.Text == "Scrap")
                            {
                                StkQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ScrapStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                                GrdGenMatIss.Rows[i].Cells[5].Value = OldQty + StkQty;
                            }
                            else
                            {
                                StkQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                                GrdGenMatIss.Rows[i].Cells[5].Value = OldQty + StkQty;
                            }
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                            GrdGenMatIss.Rows[i].Cells[5].Value = OldQty + StkQty;
                        }
                        GrdGenMatIss.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["IssQty"].ToString();
                        GrdGenMatIss.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
            
        private void TxtIssueNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtIssueNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_GenMatIssHd", "IssueNo", TxtIssueNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtIssueNo.Text = "";
                        TxtIssueNo.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtIssueDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }
      
        private void TxtIssueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;

                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtIssueDate);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }
                //}
                //else
                //{
                //    e.Handled = false;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtIssueDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtIssueDate.Text.Length < 10)
                {
                    SW.IsDate(TxtIssueDate.Text);
                    TxtIssueDate.Clear();
                    TxtIssueDate.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "")
                    {
                        if (CmbType.Text == "Quality")
                        {
                            if (CmpReqType.Text != "")
                            {
                                if (TxtLocationCode.Text != "")
                                {
                                    Callsearch("MatView");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Location", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            Callsearch("MatView");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS3, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtReqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbType.Text != "")
                        {
                            if (CmbType.Text == "Quality")
                            {
                                if (CmpReqType.Text != "")
                                {
                                    if (TxtLocationCode.Text != "")
                                    {
                                        Callsearch("MatView");
                                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please select the Location", SW.strCompanyName);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                Callsearch("MatView");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                        }
                    }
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
       
        private void TxtReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text != "")
                    {
                        if (CmbType.Text == "Quality")
                        {
                            if (CmpReqType.Text != "")
                            {
                                if (TxtLocationCode.Text != "")
                                {
                                    Callsearch("MatView");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Location", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            Callsearch("MatView");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }
       
        private void TxtReqDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtReqDate);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void TxtReqDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtReqDate.Text.Length < 10)
                {
                    SW.IsDate(TxtReqDate.Text);
                    TxtReqDate.Clear();
                    TxtReqDate.Focus();
                }
                else if (TxtReqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Request Date", Convert.ToDateTime(TxtIssueDate.Text), Convert.ToDateTime(TxtReqDate.Text), "Issue Date") == false)
                    {
                        TxtReqDate.Text = "";
                        TxtReqDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtIssueDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtReqDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdGenMatIss_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdGenMatIss.CurrentCell.ColumnIndex == 7)
                {
                    for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
                    {
                        Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                        Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                        if (IssQty > ReqQty)
                        {
                            MessageBox.Show("Issued Quantity should ot be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdGenMatIss.Rows[i].Cells[6].Value = "";
                        }
                        //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));

                        //if (IssQty > StkQty)
                        //{
                        //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        //    GrdGenMatIss.Rows[i].Cells[5].Value = "";
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
                     
        private void GrdGenMatIss_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdGenMatIss.CurrentCell.ColumnIndex == 6 || GrdGenMatIss.CurrentCell.ColumnIndex == 7)
                {
                    for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
                    {
                        Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                        Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                        String GroupCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[0].Value);
                        String MatCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value);
                        OldQty = 0.00;
                        if (IssQty > ReqQty)
                        {
                            MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdGenMatIss.Rows[i].Cells[6].Value = "";
                            return;
                        }

                        Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                        OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                        if (IssQty > StkQty + OldQty)
                        {
                            MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdGenMatIss.Rows[i].Cells[6].Value = "";
                        }

                    }
                }
                if (GrdGenMatIss.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (Convert.ToString(GrdGenMatIss.CurrentRow.Cells[2].Value) == "")
                {
                    GrdGenMatIss.CurrentRow.Cells[6].ReadOnly = true;
                }
                else
                {
                    GrdGenMatIss.CurrentRow.Cells[6].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdGenMatIss_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdGenMatIss.CurrentCell.ColumnIndex == 4 || GrdGenMatIss.CurrentCell.ColumnIndex == 6)
                {
                    for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
                    {
                        Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                        Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                        String GroupCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[0].Value);
                        String MatCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value);
                        OldQty = 0.00;
                        if (IssQty > ReqQty)
                        {
                            MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdGenMatIss.Rows[i].Cells[6].Value = "";
                            return;
                        }
                        //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                        //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo", TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                        //if (IssQty > StkQty + OldQty)
                        //{
                        //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        //    GrdGenMatIss.Rows[i].Cells[5].Value = "";
                        //}
                    }
                }
                if (GrdGenMatIss.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }

                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GrdGenMatIss_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F2;
                //if (e.KeyCode == Keys.Enter)
                //{
                //    e.SuppressKeyPress = true;
                //    SW.SWGridLastColRowGen(GrdGenMatIss, 0, 13);
                //}
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdGenMatIss.RowCount > 1)
                    {
                        if (MessageBox.Show("Do You Want To Delete The Row", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.STRowDelete(GrdGenMatIss);
                        }
                    }
                }
                SW.SWRowHeaderNo(GrdGenMatIss);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdGenMatIss_Validated(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                    String GroupCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[0].Value);
                    String MatCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss.Rows[i].Cells[6].Value = "";
                        return;
                    }
                    Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                   
                    OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void GrdGenMatIss_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGenMatIss);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGenMatIss_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "General Issue");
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(TxtIssueDate.Text), Convert.ToDateTime(TxtReqDate.Text), "Issue Date") == false)
                    {
                        TxtReqDate.Text = "";
                        TxtReqDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_GenMatIssHd", "IssueNo", TxtIssueNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {

                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update not allow", CompanyName);
                        StrAction = "Update";
                        return;
                    }

                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (CmbType.Text == "Quality")
                    {
                        if (CmpReqType.Text != "")
                        {
                        }
                        else
                        {
                            MessageBox.Show("Please select the Stock Type",SW.strCompanyName);
                            return;
                        }

                    }
                    if (SW.SWGridValidate(GrdGenMatIss))
                    {
                        if (SW.ChkReverseData("This Issue No", "Tbl_MatReturnInspHd", "ReturnNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text, "", "", "Material Return Inspection"))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {

                                if (ChkStkQty() == false)
                                {
                                    return;
                                }

                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectGenMatIssue(MdlAuto.StrAccYear,"Fill","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["IssueNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value =Convert.ToDateTime (DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Department"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectGenMatIssue(MdlAuto.StrAccYear, "FillShow","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["IssueNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value =Convert.ToDateTime (DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Department"].ToString();
            //    }
            //}
        }

        private void FrmGenMatIss_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "General Issue");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGenMatIss.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    CmbType.SelectedIndex = -1;
                    CmbType.Enabled = true;
                    CmpReqType.SelectedIndex = -1;
                    CmpReqType.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();      
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSIssNo.Clear();
                txtItemCode.Clear();
                FillGrid1();
                TxtSIssNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void TxtSIssNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("IssueNo");
                FrmView fv = new FrmView(this, "GMI");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSIssNo, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("IssueNo");
                        FrmView fv = new FrmView(this, "GMI");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("IssueNo");
                    FrmView fv = new FrmView(this, "GMI");
                    fv.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "General Issue");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value);
                        TxtIssueNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value);
                        string[] no = sp.Split('/');
                        TxtIssueNo.Text = no[0].Substring(no[0].Length - 8, 8);
                        TxtAccYear.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "SelectDt");
                        TbGenMatIss.SelectedTab = Add;
                        CmbType.Enabled = false;
                        CmpReqType.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");                       
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 6)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "General Issue");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Issue No", "Tbl_MatReturnInspHd", "ReturnNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "Material Return Inspection"))
                        {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteGenMatIssue(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSIssNo.Clear();
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }                                            
                        }
                    }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSIssNo.Text != "")
                {
                    //GrdOperation.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectGenMatIssue(TxtSIssNo.Text, "textChanged","");
                    GrdOperation.DataSource = DS.Tables[0];
                    //int row = DS.Tables[0].Rows.Count;
                    //if (row>0)
                    //{
                    //    for(int i=0;i<row;i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Department"].ToString();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbGenMatIss_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbGenMatIss.SelectedTab.Text == "Edit")
                {
                    GrdGenMatIss.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtIssue.Text = MdlAuto.StrUserName;
                    CmbType.SelectedIndex = -1;
                    
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdGenMatIss.Rows.Clear();
                        SW.SWCntrlsClear(this);                     
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtIssue.Text = MdlAuto.StrUserName;
                        CmbType.SelectedIndex = -1;
                        CmbType.Enabled = true;
                        CmpReqType.SelectedIndex = -1;
                        CmpReqType.Enabled = true;

                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();     
                    }
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    CmbType.Enabled = true;
                    CmpReqType.Enabled = true;
                }
                else
                {
                    CmbType.Enabled = false;
                    CmpReqType.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                        FrmV.Show(this);
                        CodeGen();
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                    e.Handled = true;
                    CodeGen();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
        private void TxtRec_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }    
        }

        private void TxtRec_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;  
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRec_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true; 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRec_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRec_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssue_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Issue");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }    
        }

        private void TxtIssue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GMI");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssue_Enter(object sender, EventArgs e)
        {
            lblis.Visible = true;
        }

        private void TxtIssue_Leave(object sender, EventArgs e)
        {
            lblis.Visible = false;
        }


        private bool ChkStkQty()
        {
            bool ChkFlag = true;

            for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
            {
                Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                String GroupCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[0].Value);
                String MatCode = Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value);
                OldQty = 0.00;
                if (IssQty > ReqQty)
                {
                    MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    ChkFlag = false;
                    return ChkFlag;
                }
                Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                if (IssQty > StkQty + OldQty)
                {
                    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                }
            }
            return ChkFlag;
        
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "General")
            {
                CmpReqType.SelectedIndex = -1;
                CmpReqType.Enabled = false;

            }
            else
            {
                CmpReqType.Enabled = true;
            }
        }

        private void CmpReqType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //GrdGenMatIss.Rows.Clear();
        }

        private void CmpReqType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmpReqType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void txtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                FrmView fv = new FrmView(this, "GMI");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtItemCode, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        FrmView fv = new FrmView(this, "GMI");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    FrmView fv = new FrmView(this, "GMI");
                    fv.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtItemCode.Text != "")
                {
                    //GrdOperation.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectGenMatIssue("", "Get", txtItemCode.Text);
                    GrdOperation.DataSource = DS.Tables[0];
                    //int row = DS.Tables[0].Rows.Count;
                    //if (row>0)
                    //{
                    //    for(int i=0;i<row;i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Department"].ToString();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
    }
}