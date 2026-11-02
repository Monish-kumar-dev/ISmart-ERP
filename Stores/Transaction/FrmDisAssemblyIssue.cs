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
    public partial class FrmDisAssembleIssue : Form
    {
        int _intIncNo;
        Double StkQty,OldQty;
        String ErrorResult, StrAction;        
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;

        public FrmDisAssembleIssue()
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
                    qry = "Select Sum(Qty)as Quantity From Tbl_ReWorkStock where LocationCode='" + TxtLocationCode.Text + "' and  PartCode='" + MatCode + "' and Round(Qty,0)>0 ";
                }
                else if (CmpReqType.Text == "ReturnToParty")
                {
                    qry = "Select Sum(Qty)as Quantity From Tbl_PartyReturnStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Round(Qty,0)>0 ";
                }
                else if (CmpReqType.Text == "Scrap")
                {
                    qry = "Select Sum(Qty)as Quantity From tbl_scrapstock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Round(Qty,0)>0 ";
                }
                else 
                {
                    qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Round(Quantity,0)>0 ";
                }
            }
            else
            {
                qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocationCode.Text + "' and  ItemCode='" + MatCode + "' and Round(Quantity,0)>0 ";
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
            for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GrdGenMatIss[i + 1 ,5]) > 0)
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
                 SW.SetFunctionalrights("Stores", "DisAssemble Issue");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                LblHelp.Visible = false;
                SW.SWRowHeaderNocomp(GrdGenMatIss);
                SW.SWRowHeaderNocomp(GrdOperation);
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;
                GrdGenMatIss.Enabled = true;
                SW.SWFormButtonStatus(this, "");
              //  FillGrid();
                TxtLocationCode.Focus();
                TxtIssue.Text = MdlAuto.StrUserName;
                CodeGenNew();

                DtData1.Columns.Add(new DataColumn("IssueNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("RequestNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("JobcardNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(String)));
                DtData1.Columns.Add(new DataColumn("IssueQty", typeof(Double)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                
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
                _intIncNo = SW.SWGetMaxCode("Tbl_DisAssemblyIssHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text = "DIS" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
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
                _intIncNo = SW.SWGetMaxCode("Tbl_DisAssemblyIssHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text = "DIS" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                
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
            DtData.Columns.Add(new DataColumn("Itemname", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("IssQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));

            for (int i = 0; i < GrdGenMatIss.Rows.Count  - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["IssueNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdGenMatIss[i + 1, 1]);
                DRow["Itemname"] = Convert.ToString(GrdGenMatIss[i + 1, 2]);
                DRow["CustomerPartNo"] = Convert.ToString(GrdGenMatIss[i + 1, 3]);
                DRow["ReqQty"] = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                DRow["IssQty"] = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                DRow["Remarks"] = Convert.ToString(GrdGenMatIss[i + 1, 6]);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtInsert = BL.DisAssemblyIssue(Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text), TxtIssueDate.Text, _intIncNo, TxtAccYear.Text, TxtReqNo.Text, TxtReqDate.Text, TxtRemarks.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, TxtLocationCode.Text, TxtIssue.Text, TxtRec.Text, DtAllocate1);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error")
            {
               // MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                MessageBox.Show("Issue No" + " " + TxtIssueNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               DtData.Rows.Clear();
                DtData1.Rows.Clear();
                //GrdGenMatIss.Clear();
                //GrdGenMatIss.Refresh();
                GrdGenMatIss.DataSource = null;
               GrdGenMatIss.Rows.Count = 1;
                //GrdGenMatIss.Rows.Count = 2;

                //if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    FrmRptView frmrep = new FrmRptView("Reports\\GenIssMat.rpt", ("({Tbl_DisAssemblyIssHd.IssueNo} = '") + Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text) + "')", "Bt", "", "", 0, "");
                //    frmrep.Show();
                //    frmrep.BringToFront();
                //}
                
              
              SW.SetFunctionalrights("Stores", "DisAssemble Issue");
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
                        SW.SWComSearch("select distinct IssueNo,IssueDate,RequestNo from Tbl_DisAssemblyIssHd where  AccYear='" + MdlAuto.StrAccYear + "'  ", "IssueNo", "IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "RequestNo", "Request No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                  
                    case "MatView":
                        SW.SWComSearch("select distinct a.RequestNo,a.RequestDate  from ViWDisAssemblyReqIssPnd a,Tbl_DisAssembleReqHd b where  a.RequestNo=b.ReqNo  and  a.LocationCode='" + TxtLocationCode.Text + "' and a.RequestDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "MatView", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    dt = BL.DisAssemblyMatIssueSelect(FrmView.listvar);
                    if (dt.Rows.Count > 0)
                    {
                        GrdGenMatIss.Rows.Count = 1;
                        int RowCount;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdGenMatIss.Rows.Add();
                            RowCount = GrdGenMatIss.Rows.Count;

                            GrdGenMatIss[GrdGenMatIss.Rows.Count - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                            GrdGenMatIss[GrdGenMatIss.Rows.Count - 1, 2] = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GrdGenMatIss[GrdGenMatIss.Rows.Count - 1, 3] = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GrdGenMatIss[GrdGenMatIss.Rows.Count - 1, 4] = dt.Rows[i]["Qty"].ToString();
                            GrdGenMatIss[GrdGenMatIss.Rows.Count - 1, 5] = "0";
                        }
                    }
                    break;

                case "IssueNo":                    
                    TxtSIssNo.Text = FrmView.listvar;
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

        public void DisplayHeaderTable(String Issueno, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectDisAssemblyIssue(Issueno, "SelectHd","");               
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
                    TxtIssue.Text = DS.Tables[0].Rows[0]["IssueBy"].ToString();
                    TxtRec.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
            
                    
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
                DataTable DS = new DataTable();
                DS = BL.DeleteDisAssemblyIssue(IssueNo, "SelectDt","");
                int row = DS.Rows.Count;
                GrdGenMatIss.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        GrdGenMatIss.Rows.Add();
                        GrdGenMatIss[i + 1, 1] = DS.Rows[i]["ItemCode"].ToString();
                        GrdGenMatIss[i + 1, 2] = DS.Rows[i]["Itemname"].ToString();
                        GrdGenMatIss[i + 1, 3] = DS.Rows[i]["CustomerPartNo"].ToString();
                        GrdGenMatIss[i + 1, 4] = DS.Rows[i]["ReqQty"].ToString();
                        GrdGenMatIss[i + 1, 5] = DS.Rows[i]["IssQty"].ToString();
                        GrdGenMatIss[i + 1, 6] = DS.Rows[i]["Remarks"].ToString();


                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayIssueTable(String DesMemoNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.DeleteDisAssemblyIssue(DesMemoNo, "SelectInner","");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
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
                    if (SW.ChkRepeatData("Tbl_DisAssemblyIssHd", "IssueNo", TxtIssueNo.Text + "/" + TxtAccYear.Text) == false)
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
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("MatView");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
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
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("MatView");
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select the Location", SW.strCompanyName);
                        }
                    }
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
       
        private void TxtReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("MatView");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Please select the Location", SW.strCompanyName);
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
                //if (GrdGenMatIss.CurrentCell.ColumnIndex == 7)
                //{
                //    for (int i = 0; i < GrdGenMatIss.RowCount - 1; i++)
                //    {
                //        Double IssQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[6].Value);
                //        Double ReqQty = Convert.ToDouble(GrdGenMatIss.Rows[i].Cells[4].Value);
                //        if (IssQty > ReqQty)
                //        {
                //            MessageBox.Show("Issued Quantity should ot be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //            GrdGenMatIss.Rows[i].Cells[6].Value = "";
                //        }
                //        //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));

                //        //if (IssQty > StkQty)
                //        //{
                //        //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //        //    GrdGenMatIss.Rows[i].Cells[5].Value = "";
                //        //}
                //    }
                //}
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
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    String MatCode = Convert.ToString(GrdGenMatIss[i + 1, 1]);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "";
                    }
                    Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss[i + 1, 1]));
                    OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_DisAssemblyIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "";
                    }
                }
                if (GrdGenMatIss.Rows.Count > 1)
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
                    if (GrdGenMatIss.Rows.Count > 1)
                    {
                        if (MessageBox.Show("Do You Want To Delete The Row", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.C1RowDelete(GrdGenMatIss);
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdGenMatIss);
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
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss[i+1,5]);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "";
                        return;
                    }
                    //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                   
                    //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    //if (IssQty > StkQty + OldQty)
                    //{
                    //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    //    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    //}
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

                SW.SWRowHeaderNocomp(GrdGenMatIss);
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
             SW.SetFunctionalrights("Stores", "DisAssemble Issue");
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
                    if (SW.ChkRepeatData("Tbl_DisAssemblyIssHd", "IssueNo", TxtIssueNo.Text + "/" + TxtAccYear.Text))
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
                    if (SW.SWFlxGridValidate(GrdGenMatIss))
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
            DataSet DS = new DataSet();
            DS = BL.SelectDisAssemblyIssue(MdlAuto.StrAccYear,"Fill","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNoComp(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }

               /* for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation[GrdOperation.Rows.Count - 1, 1] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                    GrdOperation[GrdOperation.Rows.Count - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                    GrdOperation[GrdOperation.Rows.Count - 1, 3] = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                }*/
            
           
        }
        private void FillGrid1()
        {
            DataSet DS = new DataSet();
            DS = BL.SelectDisAssemblyIssue(MdlAuto.StrAccYear, "FillShow","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNoComp(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
                /*for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation[GrdOperation.Rows.Count - 1, 1] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                    GrdOperation[GrdOperation.Rows.Count - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                    GrdOperation[GrdOperation.Rows.Count - 1, 3] = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                }*/
            
            //SW.SWRowHeaderNoComp(GrdOperation);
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
                  SW.SetFunctionalrights("Stores", "DisAssemble Issue");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdGenMatIss.Rows.Count = 1;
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
              FrmView fv = new FrmView(this, "DMI");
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
                LblHelp2.Visible = true;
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
                      FrmView fv = new FrmView(this, "DMI");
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
                  FrmView fv = new FrmView(this, "DMI");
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
          

        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {

                SW.SWRowHeaderNocomp(GrdOperation);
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
                SW.SWRowHeaderNocomp(GrdOperation);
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
                    //GrdOperation.Rows.Count=1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectDisAssemblyIssue(TxtSIssNo.Text, "textChanged","");
                    //GrdOperation.DataSource = DS.Tables[0];
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNoComp(GrdOperation);

                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdOperation.Rows.Add();
                        //    GrdOperation[GrdOperation.Rows.Count - 1, 1] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                        //    GrdOperation[GrdOperation.Rows.Count - 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                        //    GrdOperation[GrdOperation.Rows.Count - 1, 3] = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                        //}
                    }
                }
                //SW.SWRowHeaderNoComp(GrdOperation);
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
                    //GrdGenMatIss.Clear();
                    GrdGenMatIss.Rows.Count = 1;
                    //GrdGenMatIss.Refresh();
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
                        GrdGenMatIss.Rows.Count = 1;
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DMI");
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
        private bool ChkStkInnQty()
        {
            bool ChkFlag = true;
            Double IssQty = 0;
            Double ReqQty = 0;
            for (int i = 0; i < FlxJobInn.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxJobInn[i + 1, 8]) == "True")
                {
                    IssQty = IssQty + Convert.ToDouble(FlxJobInn[i + 1, 7]);
                    ReqQty = Convert.ToDouble(TxtInnIssueQty.Text);
                    String MatCode = Convert.ToString(GrdGenMatIss[i + 1, 1]);
                    OldQty = 0.00;
                }
                else
                {
                    ChkFlag = false;
                }
                if (IssQty > ReqQty)
                {
                    MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdGenMatIss[i + 1, 5] = "";
                    ChkFlag = false;
                    return ChkFlag;
                }
                //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss[i + 1, 1]));
                //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_DisAssemblyIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                //if (IssQty > StkQty + OldQty)
                //{
                //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //    GrdGenMatIss[i + 1, 5] = "";
                //}
            }
            return ChkFlag;

        }

        private bool ChkStkQty()
        {
            bool ChkFlag = true;

            for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
            {
                Double IssQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                String MatCode = Convert.ToString(GrdGenMatIss[i + 1, 1]);
                OldQty = 0.00;
                if (IssQty > ReqQty)
                {
                    MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdGenMatIss[i + 1, 5] = "";
                    ChkFlag = false;
                    return ChkFlag;
                }
                //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss[i + 1, 1]));
                //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_DisAssemblyIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                //if (IssQty > StkQty + OldQty)
                //{
                //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //    GrdGenMatIss[i + 1, 5] = "";
                //}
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

        private void GrdOperation_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdOperation.MouseRow > 0)
            {
                int selectedRow = GrdOperation.Row;
                if (selectedRow >= 1)
                {
                    if (Convert.ToString(GrdOperation[selectedRow, 1]) != "")
                    {
                        if (GrdOperation.ColSel == 4)
                        {
                          SW.SetFunctionalrights("Stores", "DisAssemble Issue");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";

                            string sp = (Convert.ToString(GrdOperation[selectedRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtIssueNo.Text = Convert.ToString(GrdOperation[selectedRow, 1]);
                            string[] no = sp.Split('/');
                            TxtIssueNo.Text = no[0].Substring(no[0].Length - 8, 8);
                            DisplayHeaderTable(Convert.ToString(GrdOperation[selectedRow, 1]), "SelectHd");
                            DisplayDtTable(Convert.ToString(GrdOperation[selectedRow, 1]), "SelectDt");
                            DisplayIssueTable(Convert.ToString(GrdOperation[selectedRow, 1]), "SelectInner");
                            SW.SWFormButtonStatus(this, "Update");
                            TbGenMatIss.SelectedTab = Add;
                        }
                        else if (GrdOperation.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Stores", "DisAssemble Issue");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.DeleteDisAssemblyIssue(Convert.ToString(GrdOperation[selectedRow, 1]), "Delete","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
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
        }

        private void GrdGenMatIss_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "0";
                        return;
                    }
                    //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));

                    //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    //if (IssQty > StkQty + OldQty)
                    //{
                    //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    //    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    //}

                }
                if (GrdGenMatIss.ColSel == 5)
                {
                    int Selectedrow = GrdGenMatIss.Row;
                    TxtInnPartNo.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 1]);
                    TxtInnIssueQty.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 5]);
                    if (ChkInnerData(DtData1, "DtData1", TxtInnPartNo.Text) == true)
                    {
                        FillInnerGridIssue(DtData1, "DtData1");
                        panel1.Visible = true;
                        panel1.BringToFront();
                    }
                    else
                    {
                        FlxJobInn.Rows.Count = 1;
                        panel1.Visible = true;
                        panel1.BringToFront();
                        TxtInnPartNo.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 1]);
                        TxtInnIssueQty.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 5]);
                        DataSet dt = new DataSet();
                        dt = BL.SelectDisAssemblyIssue(TxtReqNo.Text, "PendingDisassemble", TxtInnPartNo.Text);
                        if (dt.Tables[0].Rows.Count > 0)
                        {
                            for (int j = 0; j < dt.Tables[0].Rows.Count; j++)
                            {
                                FlxJobInn.Rows.Add();
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 1] = Convert.ToString(dt.Tables[0].Rows[j]["JobCardNo"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 2] = Convert.ToString(dt.Tables[0].Rows[j]["JobCardDate"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 3] = Convert.ToString(dt.Tables[0].Rows[j]["ItemCode"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 4] = Convert.ToString(dt.Tables[0].Rows[j]["ItemName"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 5] = Convert.ToString(dt.Tables[0].Rows[j]["UOM"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 6] = Convert.ToString(dt.Tables[0].Rows[j]["Qty"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 7] = "0";
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 8] = "True";
                            }
                            SW.SWRowHeaderNoComp(FlxJobInn);

                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGenMatIss_Validated_1(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "0";
                        return;
                    }
                    //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));

                    //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    //if (IssQty > StkQty + OldQty)
                    //{
                    //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    //    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            if (SW.SWFlxGridValidate(FlxJobInn))
            {
                if (ChkStkInnQty() == false)
                {
                    return;
                }
                InnerDataDel(DtData1);

                int count = FlxJobInn.Rows.Count;
                for (int i = 0; i < FlxJobInn.Rows.Count - 1; i++)
                {
                    if ((Convert.ToString(FlxJobInn[i + 1, 8])) == "True")
                    {

                        String com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
                        DRow1 = DtData1.NewRow();
                        DRow1["IssueNo"] = Convert.ToString(com);
                        DRow1["RequestNo"] = Convert.ToString(TxtReqNo.Text);
                        DRow1["ItemCode"] = Convert.ToString(FlxJobInn[i + 1, 3]);
                        DRow1["JobcardNo"] = Convert.ToString(FlxJobInn[i + 1, 1]);
                        DRow1["Qty"] = Convert.ToString(FlxJobInn[i + 1, 6]);
                        DRow1["IssueQty"] = Convert.ToString(FlxJobInn[i + 1, 7]);
                        DRow1["SlNo"] = Convert.ToInt32(i + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }


                }
                panel1.Visible = false;
                panel1.SendToBack();
            }
        }
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String RequestNo = Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = TxtInnPartNo.Text;

                        if ((DtData1.Rows[j - 1]["RequestNo"].ToString() == TxtReqNo.Text  && DtData1.Rows[j - 1]["ItemCode"].ToString() == PartCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerData(DataTable DataTab, String st, string RetCode)
        {

            bool ChkInnerData = false;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData1")
            {
                FlxJobInn.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;

                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if (((DtData1.Rows[inti]["RequestNo"].ToString() ==TxtReqNo.Text) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode)))
                    {
                        ChkInnerData = true;
                        intr += 1;
                    }
                }

            }
            return ChkInnerData;
        }
        private void FillInnerGridIssue(DataTable DataTab, String st)
        {
            try
            {
                String str = null;
                str = DataTab.ToString();

                if (st == "DtData1")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    FlxJobInn.Rows.Count = 1;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["RequestNo"].ToString() == TxtReqNo.Text) && (DtData1.Rows[inti]["ItemCode"].ToString() == TxtInnPartNo.Text) )
                        {
                            FlxJobInn.Rows.Add();
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 1] = DataTab.Rows[inti]["JobcardNo"].ToString();
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 2] = SW.SWGet_Name("JobCardDate","ViwJobCard","JobCardNo",DataTab.Rows[inti]["JobcardNo"].ToString());
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 3] = DataTab.Rows[inti]["ItemCode"].ToString();
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHD", "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 5] = SW.SWGet_Name("UOM", "Tbl_ItemHD", "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 6] = DataTab.Rows[inti]["Qty"].ToString();
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 7] = DataTab.Rows[inti]["IssueQty"].ToString();
                            FlxJobInn[FlxJobInn.Rows.Count - 1, 8] = "True";
                            intr += 1;
                        }

                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblReqDate_Click(object sender, EventArgs e)
        {

        }

        private void BtninnCancel_Click(object sender, EventArgs e)
        {
            FlxJobInn.Rows.Count = 1;
            panel1.Visible = false;
            panel1.SendToBack();

        }

        private void GrdGenMatIss_Leave(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {
                    Double IssQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                    Double ReqQty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    OldQty = 0.00;
                    if (IssQty > ReqQty)
                    {
                        MessageBox.Show("Issued Quantity should not be greater than Requested Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdGenMatIss[i + 1, 5] = "0";
                        return;
                    }
                    //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));

                    //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo",TxtLocationCode.Text+""+ TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                    //if (IssQty > StkQty + OldQty)
                    //{
                    //    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    //    GrdGenMatIss.Rows[i].Cells[6].Value = "";
                    //}

                }
                if (GrdGenMatIss.ColSel == 5)
                {
                    int Selectedrow = GrdGenMatIss.Row;
                    TxtInnPartNo.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 1]);
                    TxtInnIssueQty.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 5]);
                    if (ChkInnerData(DtData1, "DtData1", TxtInnPartNo.Text) == true)
                    {
                        FillInnerGridIssue(DtData1, "DtData1");
                        panel1.Visible = true;
                        panel1.BringToFront();
                    }
                    else
                    {
                        FlxJobInn.Rows.Count = 1;
                        panel1.Visible = true;
                        panel1.BringToFront();
                        TxtInnPartNo.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 1]);
                        TxtInnIssueQty.Text = Convert.ToString(GrdGenMatIss[Selectedrow, 5]);
                        DataSet dt = new DataSet();
                        dt = BL.SelectDisAssemblyIssue(TxtReqNo.Text, "PendingDisassemble", TxtInnPartNo.Text);
                        if (dt.Tables[0].Rows.Count > 0)
                        {
                            for (int j = 0; j < dt.Tables[0].Rows.Count; j++)
                            {
                                FlxJobInn.Rows.Add();
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 1] = Convert.ToString(dt.Tables[0].Rows[j]["JobCardNo"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 2] = Convert.ToString(dt.Tables[0].Rows[j]["JobCardDate"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 3] = Convert.ToString(dt.Tables[0].Rows[j]["ItemCode"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 4] = Convert.ToString(dt.Tables[0].Rows[j]["ItemName"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 5] = Convert.ToString(dt.Tables[0].Rows[j]["UOM"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 6] = Convert.ToString(dt.Tables[0].Rows[j]["Qty"]);
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 7] = "0";
                                FlxJobInn[FlxJobInn.Rows.Count - 1, 8] = "True";
                            }
                            SW.SWRowHeaderNoComp(FlxJobInn);

                        }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
    }
}