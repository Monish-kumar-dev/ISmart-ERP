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
    public partial class FrmDisAssemblyEntry : Form
    {
        int _intIncNo;
        Double StkQty,OldQty;
        String ErrorResult, StrAction;        
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmDisAssemblyEntry()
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

        private void FrmGenMatIss_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Dis Assemble Entry");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                LblHelp.Visible = false;
                SW.SWRowHeaderNocomp(GrdGenMatIss);
                SW.SWRowHeaderNocomp(GrdOperation);
                DTP1.Value = DateTime.Now;
                //DTP2.Value = DateTime.Now;
                GrdGenMatIss.Enabled = true;
                SW.SWFormButtonStatus(this, "");
                TxtLocationCode.Focus();
                TxtIssue.Text = MdlAuto.StrUserName;
                //CodeGenNew();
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
                }
                else if(StrAction =="Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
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
                _intIncNo = SW.SWGetMaxCode("Tbl_DisAssemblyEntryHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text = "DIE" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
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
                _intIncNo = SW.SWGetMaxCode("Tbl_DisAssemblyEntryHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtIssueNo.Text = "DIE" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                
            }
        }


        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                  CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtIssueNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Itemname", typeof(String)));
            DtData.Columns.Add(new DataColumn("Norms", typeof(String)));
            DtData.Columns.Add(new DataColumn("ExpQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AccQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Scrap", typeof(Double)));
            DtData.Columns.Add(new DataColumn("LotNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdGenMatIss.Rows.Count  - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdGenMatIss[i + 1, 1]);
                DRow["Itemname"] = Convert.ToString(GrdGenMatIss[i + 1, 2]);
                DRow["Norms"] = Convert.ToString(GrdGenMatIss[i + 1, 3]);
                DRow["ExpQty"] = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                DRow["AccQty"] = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                DRow["Scrap"] = Convert.ToDouble(GrdGenMatIss[i + 1, 6]);
                DRow["LotNo"] = Convert.ToString(GrdGenMatIss[i + 1, 7]);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.DisAssemblyEntry(Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text),TxtIssueDate.Text, _intIncNo, TxtAccYear.Text, TxtReqNo.Text, TxtReqDate.Text, TxtRemarks.Text,
            SWOT_MFG.MdlAuto.StrUserName, TxtPartCode.Text, FlagType, DtAllocate, TxtLocationCode.Text, TxtIssue.Text, TxtRec.Text, TxtQty.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")));
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error")
            {
               // MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                MessageBox.Show("Entry No" + " " + TxtIssueNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                
                DtData.Rows.Clear();
                GrdGenMatIss.Rows.Count = 1;
               // GrdGenMatIss.Rows.Count = 2;

                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\GenIssMat.rpt", ("({Tbl_DisAssemblyEntryHd.IssueNo} = '") + Convert.ToString(TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text) + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Dis Assemble Entry");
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
                        SW.SWComSearch("select distinct EntryNo,EntryDate,IssueNo from Tbl_DisAssemblyEntryHd where 1=1 and AccYear='" + MdlAuto.StrAccYear + "'and  EntryDate Between Convert(datetime,'" + DTPFrom.Text + "',103) and Convert(datetime,'" + DTPTO.Text + "',103)  ", "IssueNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "IssueNo", "Issue No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                  
                    case "MatView":
                        SW.SWComSearch("select Distinct IssueNo,ItemCode,IssQty,CustomerPartNo from ViwDisAssIssPnd where 1=1 ", "MatView", "IssueNo", "ItemCode", this, "where", "Issue No", "Item Code", "Desc", "IssQty", "Issue Qty", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "BomItem":
                        SW.SWComSearch("select Distinct MaterialCode,MaterialName,Quantity from Tbl_BOMDt where 1=1 and  PartCode='" + TxtPartCode.Text + "'", "BomItem", "MaterialCode", "MaterialName", this, "where", "Item Code", "Item Name", "Asc", "Quantity", "Norms", "", "", "", "", "", "", "", "", "", 0, "");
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
                    TxtPartCode.Text = FrmView.ListSubVar;
                    TxtQty.Text = FrmView.ListSubVar1;

                     double _Qty, Norms, _Amount, TotalAmt, _accessibleAmt;
                    _Amount = 0; TotalAmt = 0; 
                    Double totamt = 0.00;
           
            DataSet DS = new DataSet();
            DS = BL.SelectDisAssemblyEntry("", TxtPartCode.Text, "AutoFillItem");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdGenMatIss.Rows.Add();
                    GrdGenMatIss[i + 1, 0] = Convert.ToInt32(i + 1);
                    GrdGenMatIss[i + 1, 1] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    GrdGenMatIss[i + 1, 2] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                    GrdGenMatIss[i + 1, 3] = DS.Tables[0].Rows[i]["Quantity"].ToString();

                    _Qty = Convert.ToDouble(FrmView.ListSubVar1);
                    Norms = Convert.ToDouble(GrdGenMatIss[i + 1, 3]);

                    _Amount = Convert.ToDouble(_Qty * Norms);
                    GrdGenMatIss[i + 1, 4] = _Amount;
                    GrdGenMatIss[i + 1, 5] = _Amount;
                    //GrdGenMatIss[i + 1, 4] = Math.Round(_Amount, 2);
                    //GrdGenMatIss[i + 1, 5] = Math.Round(_Amount, 2);
                }
                SW.SWRowHeaderNocomp(GrdOperation);
            }
                    break;

                case "IssueNo":                    
                    TxtSIssNo.Text = FrmView.listvar;
                    break;

                case "Employee":
                    TxtRec.Text = FrmView.ListSubVar;
                    break;
               
                case "BomItem":

                    int RowCount = GrdGenMatIss.Rows.Count;
                    if ((GrdGenMatIss.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(GrdGenMatIss, FrmView.listvar,1))
                        {
                            RowCount = GrdGenMatIss.Rows.Count;
                            GrdGenMatIss[RowCount - 1, 1] = FrmView.listvar;
                            GrdGenMatIss[RowCount - 1, 2] = FrmView.ListSubVar;
                            GrdGenMatIss[RowCount - 1, 3] = FrmView.ListSubVar1;
                            //GrdGenMatIss[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                            CalTotal();
                        
                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdGenMatIss);
                    }
                    else
                    {
                        int selectedRow = GrdGenMatIss.Row;
                        if (SW.SWFlexGridCheckReapted(GrdGenMatIss, FrmView.listvar,1))
                        {

                            GrdGenMatIss[selectedRow, 1] = FrmView.listvar;
                            GrdGenMatIss[selectedRow, 2] = FrmView.ListSubVar;
                            GrdGenMatIss[selectedRow, 3] = FrmView.ListSubVar1;
                            CalTotal();
                          
                        }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdGenMatIss);
                    }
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

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectDisAssemblyEntry(EntryNo,"", "SelectHd");               
                if(DS.Tables[0].Rows.Count>0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                    {
                        TxtIssueDate.Text = "";
                    }
                    else
                    {
                        TxtIssueDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    TxtReqNo.Text = DS.Tables[0].Rows[0]["IssueNo"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    TxtIssue.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                    TxtRec.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                    TxtPartCode.Text = DS.Tables[0].Rows[0]["Itemcode"].ToString();
                    TxtQty.Text = DS.Tables[0].Rows[0]["Qty"].ToString();
            
            
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.DeleteDisAssemblyEntry(EntryNo, "", "SelectDt");
                int row = DS.Rows.Count;
                GrdGenMatIss.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        GrdGenMatIss.Rows.Add();
                        GrdGenMatIss[i + 1, 1] = DS.Rows[i]["ItemCode"].ToString();
                        GrdGenMatIss[i + 1, 2] = DS.Rows[i]["Itemname"].ToString();
                        GrdGenMatIss[i + 1, 3] = DS.Rows[i]["Norms"].ToString();
                        GrdGenMatIss[i + 1, 4] = DS.Rows[i]["ExpQty"].ToString();
                        GrdGenMatIss[i + 1, 5] = DS.Rows[i]["AccQty"].ToString();
                        GrdGenMatIss[i + 1, 6] = DS.Rows[i]["Scrap"].ToString();
                        GrdGenMatIss[i + 1, 7] = DS.Rows[i]["LotNo"].ToString();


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
                    if (SW.ChkRepeatData("Tbl_DisAssemblyEntryHd", "EntryNo", TxtIssueNo.Text + "/" + TxtAccYear.Text) == false)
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
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Location", SW.strCompanyName);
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
                                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please select the Location", SW.strCompanyName);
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
                    
                                if (TxtLocationCode.Text != "")
                                {
                                    Callsearch("MatView");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss[i + 1, 1]));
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
                ////if ((int)e.KeyCode == keyCode)
                ////{
                ////    if (GrdGenMatIss.RowCount > 1)
                ////    {
                ////        if (MessageBox.Show("Do You Want To Delete The Row", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                ////        {
                ////            SW.STRowDelete(GrdGenMatIss);
                ////        }
                ////    }
                ////}
                ////SW.SWRowHeaderNo(GrdGenMatIss);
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
                SW.SetFunctionalrights("Production", "Dis Assemble Entry");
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
                    if (SW.ChkRepeatData("Tbl_DisAssemblyEntryHd", "EntryNo", TxtIssueNo.Text + "/" + TxtAccYear.Text))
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
                        for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                        {
                            string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode",Convert.ToString(GrdGenMatIss[i + 1, 1]));
                            Double AccpQty = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);
                            if (a == "Yes" && AccpQty>0)
                            {
                                GrdGenMatIss.Tag = "OOOOOONOOOO";
                            }
                            else
                            {
                                GrdGenMatIss.Tag = "OOOOOOOOOOO";
                            }
                        }

                    if (SW.SWFlxGridValidate(GrdGenMatIss))
                    {
                        //if (SW.ChkReverseData("This Issue No", "Tbl_MatReturnInspHd", "ReturnNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + '/' + TxtAccYear.Text, "", "", "Material Return Inspection"))
                        //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {

                                //if (ChkStkQty() == false)
                                //{
                                //    return;
                                //}

                                ChangeRecord(StrAction);
                            }
                        //}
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
          //  GrdOperation.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectDisAssemblyEntry(MdlAuto.StrAccYear, "", "Fill");
            //GrdOperation.DataSource = DS.Tables[0];
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNocomp(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdOperation.Rows.Add();
                //    GrdOperation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdOperation[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdOperation[i + 1, 3] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                //}
                 
            
            
        }
        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectDisAssemblyEntry(MdlAuto.StrAccYear,"", "FillShow");
           // GrdOperation.DataSource = DS.Tables[0];
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNocomp(GrdOperation);

                /*for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdOperation[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdOperation[i + 1, 3] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdOperation);*/
            }
            else
            {
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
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
                    SW.SetFunctionalrights("Production", "Dis Assemble Entry");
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
                    //CodeGen();      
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                FrmV.Show(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                    FrmV.Show(this);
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
            
        }

        private void TbGenMatIss_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbGenMatIss.SelectedTab.Text == "Edit")
                {
                    GrdGenMatIss.Rows.Count = 1;
                    GrdGenMatIss.Rows.Count = 2;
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
                        GrdGenMatIss.Rows.Count = 2;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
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
               // Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss[i + 1, 1]));
                OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_DisAssemblyIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                if (IssQty > StkQty + OldQty)
                {
                    MessageBox.Show("Available Stock Is::" + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdGenMatIss[i + 1, 5] = "";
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
                            SW.SetFunctionalrights("Production", "Dis Assemble Entry");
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
                            SW.SWFormButtonStatus(this, "Update");
                            TbGenMatIss.SelectedTab = Add;
                        }
                        else if (GrdOperation.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Production", "Dis Assemble Entry");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.DeleteDisAssemblyEntry(Convert.ToString(GrdOperation[selectedRow, 1]),"", "Delete");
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

        private void GrdGenMatIss_DoubleClick(object sender, EventArgs e)
        {
            if (GrdGenMatIss.ColSel == 1)
            {
                Callsearch("BomItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                FrmV.Show(this);
            }
                
        }

        private void GrdGenMatIss_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
            LblDelRow.Visible = true;
        }

        private void GrdGenMatIss_KeyDown_1(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdGenMatIss.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdGenMatIss, GrdGenMatIss.Cols.Count, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdGenMatIss.ColSel == 1)
                {

                        Callsearch("BomItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                        FrmV.Show(this);
                }
                
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
               
                    SW.C1RowDelete(GrdGenMatIss);
               
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdGenMatIss);

            }
            SW.SWRowHeaderNocomp(GrdGenMatIss);
        }

        private void GrdGenMatIss_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = GrdGenMatIss.Row;
            if (GrdGenMatIss.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("BomItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DisAssemblyEntry");
                    FrmV.Show(this);
                }
            }
        }
        private void CalTotal()
        {


            double _Qty, Norms, _Amount, TotalAmt, _accessibleAmt;
            _Amount = 0; TotalAmt = 0; 
            Double totamt = 0.00;
           

            int selectedRow = GrdGenMatIss.Row;
            for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
            {
                Double Ncpb = Convert.ToDouble(SW.SWGet_Name("NCPB", "Tbl_bomrev", "MaterialCode", Convert.ToString(GrdGenMatIss[i + 1, 1]))); 
                _Qty = Convert.ToDouble(TxtQty.Text);
                Norms = Convert.ToDouble(GrdGenMatIss[i + 1, 3]);

                _Amount = Convert.ToDouble((_Qty * Norms) / Ncpb);
                GrdGenMatIss[i + 1, 4] = _Amount;
                //GrdGenMatIss[i + 1, 4] = Math.Round(_Amount, 2);
            }
      
        }
        private void GrdGenMatIss_LeaveCell(object sender, EventArgs e)
        {
            if (GrdGenMatIss.ColSel == 3)
            {
                CalTotal();
            }
            if (GrdGenMatIss.ColSel == 5)
            {
                double _Qty, Norms, _Amount, TotalAmt, _accessibleAmt;
                _Amount = 0; TotalAmt = 0;
                Double totamt = 0.00;


                int selectedRow = GrdGenMatIss.Row;
                for (int i = 0; i < GrdGenMatIss.Rows.Count - 1; i++)
                {

                   
                    _Qty = Convert.ToDouble(GrdGenMatIss[i + 1, 4]);
                    Norms = Convert.ToDouble(GrdGenMatIss[i + 1, 5]);

                    _Amount = Convert.ToDouble(_Qty - Norms);
                    GrdGenMatIss[i + 1, 6] = _Amount;
                    //GrdGenMatIss[i + 1, 6] = Math.Round(_Amount, 2);
                }
            }
            if (GrdGenMatIss.ColSel == 6)
            {
                int CurrentRow = GrdGenMatIss.Row;
                if (CurrentRow >= 1)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdGenMatIss[CurrentRow, 1]));

                    if (a == "Yes")
                    {
                        GrdGenMatIss.Cols[7].AllowEditing = true;
                    }
                    else
                    {
                        GrdGenMatIss.Cols[7].AllowEditing = false;
                    }
                }
            }
        }


        private void TxtSIssNo_TextChanged_2(object sender, EventArgs e)
        {
            try
            {
                if (TxtSIssNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectDisAssemblyEntry(TxtSIssNo.Text, "", "textChanged");
                    //GrdOperation.DataSource = DS.Tables[0];
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNocomp(GrdOperation);
                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdOperation.Rows.Add();
                        //    GrdOperation[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                        //    GrdOperation[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        //    GrdOperation[i + 1, 3] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                        //}
                        //SW.SWRowHeaderNocomp(GrdOperation);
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

        private void GrdGenMatIss_Click(object sender, EventArgs e)
        {
            if (GrdGenMatIss.ColSel == 7)
            {
                int CurrentRow = GrdGenMatIss.Row;
                if (CurrentRow >= 1)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdGenMatIss[CurrentRow, 1]));

                    if (a == "Yes")
                    {
                        GrdGenMatIss.Cols[7].AllowEditing = true;
                    }
                    else
                    {
                        GrdGenMatIss.Cols[7].AllowEditing = false;
                    }
                }
            }
        }

        

      
    }
}