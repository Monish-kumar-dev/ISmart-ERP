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
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using System.Net;
using System.Net.Mail;
using Excel = Microsoft.Office.Interop.Excel;


namespace SWOT_MFG
{
    public partial class FrmMacBrkReq : Form
    {
        int _intIncNo;
        string StrAction, ErrorResult;
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        SqlConnection con;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
         
         private int CurrentPageIndex = 1;
         private int TotalPage = 0;
         private const int WM_NCLBUTTONDBLCLK = 0xA3;
         private static string PrepEmpCode,MaintenCategory, ShiftCode, ItemCode,ReasonCode = "";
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

        public FrmMacBrkReq()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMBR_Load(object sender, EventArgs e)
        {
            try
            {
                new FormBorderizer(this.Controls);
                SW.SetFunctionalrights("Maintenance", "Break Down Requisition");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(GrdType);                
                label5.Visible = false;
                TxtUnit.Visible = false;
                cmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                lblPageDesc.Visible = false;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid1");
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");                                            
                CmbBDType.SelectedIndex = 0;
                TxtLocCode.Focus();
                //if (new TimeSpan(06, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(14, 00, 0) >= DateTime.Now.TimeOfDay)
                //{
                //    MessageBox.Show("SHift I");
                //}
                //else if (new TimeSpan(14, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(22, 00, 0) >= DateTime.Now.TimeOfDay)
                //{
                //    MessageBox.Show("SHift II");
                //}
                //if (new TimeSpan(22, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(06, 00, 0) >= DateTime.Now.TimeOfDay)
                //{
                //    MessageBox.Show("SHift III");
                //}

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private string SendSMS(string Mobile, string CustomerName, string EnquiryNo, string DealerName, string DealerPhoneNo, string DistributorName, string DistributorPhNo, string MovieName, string Nos, string CustAddress)
        {
                Mobile = "9003003838,7639798874,9003003837,9003003833,9884013421,8939979894,8939979893,9944947540";
              
                String Msg = " MWR Created \n MWR No:" + EnquiryNo + "\n Machine :" + MovieName + "\n MWR Date :" + DealerName + " \n Reported By :  " + DistributorName + "\n Problem : " + CustAddress + "";
               // Uri objURI = new Uri("http://dnd.justel.in/httpapi/v1/sendsms?api-token=p(cgitrz.,q2b_s*oakxjdw6nmu405973ehvfy)8&numbers="+ Mobile +"&route=2&message="+Msg+"&sender=Ghomam");
               // Uri objURI = new Uri("http://dnd.justel.in/httpapi/v1/sendsms?api-token=mw94h2v7kfnz6_rip),t51sbl(e0c8.gqjy3odxu&numbers=" + Mobile + "&route=2&message=" + Msg + "&sender=IHDIND");
               // Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymyutech&password=Cymtech@123&to=" + Mobile + "&sender=CYMYUT&message=" + Msg + "");
                
             //25-04-19  Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymyutech&password=Cymtech@123&to=" + Mobile + "&sender=CYMTEC&message=" + Msg + "");

               Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymtecds&password=Ring$2019&to=" + Mobile + "&sender=CYMTEC&message=" + Msg + "");
               
            
                 WebRequest objWebRequest = WebRequest.Create(objURI);
                WebResponse objWebResponse = objWebRequest.GetResponse();
                System.IO.Stream objStream = objWebResponse.GetResponseStream();
                StreamReader objStreamReader = new StreamReader(objStream);
                string strHTML = objStreamReader.ReadToEnd();
                MessageBox.Show("Message Send Successfully");
                return strHTML;

        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_MacBrDownRequestHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                //_intIncNo = SW.SWGetMaxCode("Tbl_MacBrDownRequestHd", "Inc_No", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                txtEntryNo.Text = "BR"+Convert.ToString(string.Format("{0:D4}", _intIncNo));
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                //TxtUnit.Text = MdlAuto.StrLoginUnit;
                SW.SWDateNow();
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {                    
                    case "Item":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "MacReqITEMSELECT", "Item","" ,"", "", "", "", "", "", "", "");
                        break;                    
                    case "MainType":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "MAINTYPEMASTER", "MainType", "", "", "", "", "", "", "", "", "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("BreakDownReqCallSearch", "BreakDownEntryno", "EntryNo", "", "", "", "", "", "", "", "", "");
                        break;
                    case "EmpName":
                        SW.SWComSearch("BreakDownReqCallSearch", "BreakDownEmployee", "EmpName", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Shift":
                        SW.SWComSearch("BreakDownReqCallSearch", "SHIFTMASTER", "Shift", "", "", "", "", "", "", "", "", "");
                        break;
                    case "MainReason":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "REASONSELECT", "MainReason","", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("BreakDownReqCallSearch", "BDMAINLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMachBreakReq(EntryNo, "SelectHd", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtenqdate.Text = "";
                    }
                    else
                    {
                        txtenqdate.Text = (Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    ItemCode = dt.Rows[0]["ItemCode"].ToString();
                    txtmaccode.Text = dt.Rows[0]["ItemCode"].ToString();                        
                    txtmacname.Text= SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                    ShiftCode = dt.Rows[0]["Shift"].ToString();
                    txtshift.Text = SW.SWGet_Name("ShiftName", "Tbl_Shift", "ShiftCode", dt.Rows[0]["Shift"].ToString());
                    txtbdtime.Text = Convert.ToDateTime(SW.SWGet_Name("BDTime", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[0]["EntryNo"].ToString())).ToString("HH:mm:ss tt");
                    txtremarks.Text = dt.Rows[0]["Remarks"].ToString();
                    CmbBDType.Text = dt.Rows[0]["BDType"].ToString();
                    txtreqby.Text = SW.SWGet_Name("UserName", "Tbl_LoginDetails", "EmployeeCode", dt.Rows[0]["RequestedBy"].ToString());                                             
                    //ReasonCode=
                    txtnof.Text = dt.Rows[0]["NatureOfFault"].ToString();
                    MaintenCategory = dt.Rows[0]["MainCode"].ToString();
                    TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                    txtreason.Text = dt.Rows[0]["Reason"].ToString();
                    cmbcategory.Text = dt.Rows[0]["Category"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void ClearText()
        {
            TxtMaintenanceType.Clear(); txtmaccode.Clear(); txtnof.Clear(); txtshift.Clear(); txtbdtime.Clear();
            txtmacname.Clear();
            txtremarks.Clear();
            TxtLocCode.Clear(); 
            TxtLocName.Clear();
            CmbBDType.SelectedIndex = -1;            
            txtEntryNo.Clear();
            txtAccYear.Clear();
            txtenqdate.Clear();
            txtremarks.Clear(); txtbdtime.Clear();TxtLocCode.Clear();
            cmbcategory.SelectedIndex = -1;
            txtreason.Clear();
        }


        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
                if (SW.ChkRepeatData("Tbl_MacBrDownRequestHd", "EntryNo", txtEntryNo.Text) == false)
                {
                    return;
                }
            }
            else if (StrAction == "Update")
            {
                _intIncNo = Convert.ToInt32(txtEntryNo.Text.Substring(2, 4));
            }
            ShiftCode = SW.SWGet_Name("ShiftCode", "Tbl_Shift", "ShiftName", txtshift.Text);
            DataTable DtInsert = new DataTable();
            string com = TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text;            
            DtInsert = BL.MachBreakReq(com.ToString(), Convert.ToString(_intIncNo), txtenqdate.Text,
            PrepEmpCode, txtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            txtremarks.Text, FlagType, MaintenCategory, ItemCode, ShiftCode, CmbBDType.Text, txtnof.Text, txtbdtime.Text,TxtLocCode.Text,cmbcategory.Text,txtreason.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + Convert.ToString(com) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                com = TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text;
                string RequestBy = txtreqby.Text;
                string MacName = txtmacname.Text;
                string noof = txtnof.Text;
                string DBDtTime = txtenqdate.Text + " " + txtbdtime.Text;
                SW.SWCntrlsClear(this);
                
                //SendSMS("8825958763", "", Convert.ToString(com), Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), "8939159810", txtreqby.Text, "8939979891", txtmacname.Text, "", txtnof.Text);

                //SendSMS("8825958763", "", Convert.ToString(com), DBDtTime , "8939159810", RequestBy, "8939979891", MacName, "", noof);
             
                //////DataTable dt = new DataTable();
                //////dt = BL.SelectMachBreakReq("", "MobileNo", "", "");

                //////if (dt.Rows.Count > 0)
                //////{
                //////    for (int i = 1; i < dt.Rows.Count; i++)
                //////    {
                //////        if (Convert.ToString(dt.Rows[i]["MobileNo"]) != "")
                //////        {

                //////            string Mobile = Convert.ToString(dt.Rows[i]["MobileNo"]);

                //////            SendSMS(Mobile, "", Convert.ToString(com), Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), "8939159810", RequestBy, "8939979891", MacName, "", noof);


                //////        }
                //////    }
                //////}


               

                SW.SetFunctionalrights("Maintenance", "Break Down Requisition");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");                
                FillGrid("FillGrid1");
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");                
                CmbBDType.SelectedIndex = 0;
                cmbcategory.SelectedIndex = -1;
                TxtLocCode.Focus();
            }

            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid(string Event)
        {
            try
            {
                GrdType.Rows.Count = 1;
                con = SW.SwotConnection();
                con.Open();
                DataTable dt = new DataTable();
                if (Event == "FillGrid1")
                {
                    dt = BL.SelectMachBreakReq("", "FillGrid1", CurrentPageIndex.ToString(), cmbPageSize.Text);
                }
                else if (Event == "FillGrid")
                {
                    dt = BL.SelectMachBreakReq("", "FillGrid", "", "");
                }
                else
                {
                    dt = BL.SelectMachBreakReq("EntryNo", "FillGrid", "", "");
                }
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdType[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                    GrdType[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdType[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    GrdType[i + 1, 4] = dt.Rows[i]["ItemName"].ToString();
                        //SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                }
                SW.SWRowHeaderNocomp(GrdType);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {              
                case "Item":
                    ItemCode = FrmViewNew.listvar;
                    txtmaccode.Text = FrmViewNew.listvar;
                    txtmacname.Text = FrmViewNew.ListSubVar;
                    txtshift.Focus();
                    break;
               
                case "EntryNo":
                    TxtSEntry.Text = FrmViewNew.listvar;
                    break;

                case "EmpName":
                    PrepEmpCode = FrmViewNew.listvar;
                    txtreqby.Text = FrmViewNew.ListSubVar;                    
                    break;
                case "MainType":
                    MaintenCategory = FrmViewNew.listvar;
                    TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                    txtmaccode.Focus();
                    break;
                case "Shift":
                    ShiftCode = FrmViewNew.listvar;
                    txtshift.Text = FrmViewNew.ListSubVar;                    
                    break;
                case "MainReason":
                    ReasonCode = FrmViewNew.listvar;
                    txtnof.Text = FrmViewNew.ListSubVar;
                    txtbdtime.Focus();
                    break;
                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;
                    
            }
        }
                     
        private void txtreqby_KeyDown(object sender, KeyEventArgs e)
        {
              int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EmpName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.Show(this);
                }
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            
            e.Handled = true;
        }
        private void txtenqdate_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtenqdate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            
        }

        private void txtreqby_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EmpName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
            FrmV.ShowDialog(this);

        }
              
        private void txtreqby_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit"))
            {
                Callsearch("EmpName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }
        
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtenqdate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
       }
         private void FrmMacBrkReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }       

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtenqdate_Enter(object sender, EventArgs e)
        {
           
                LblDate.Visible = true;
            
        }

        private void txtenqdate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (txtenqdate.Text.Length < 10)
            {
                SW.IsDate(txtenqdate.Text);
                txtenqdate.Clear();
            }
        }

        private void txtEntryNo_Validated(object sender, EventArgs e)
        {
            if (txtEntryNo.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_MacBrDownRequestHd", "EntryNo", txtEntryNo.Text + "/" + txtAccYear.Text) == false)
                    {
                        txtEntryNo.Text = "";
                        txtEntryNo.Focus();
                    }
                }
            }
        }


        private void FrmMacBrkReq_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Maintenance", "Break Down Requisition");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void lblmachelp_Click(object sender, EventArgs e)
        {

        }

        private void TxtSEntry_TextChanged(object sender, EventArgs e)
        {
           
        }
       

        private void FrmMacBrkReq_Activated(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Enter(object sender, EventArgs e)
        {
            try
            {
                lblshelp.Visible = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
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

        private void TxtSEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Leave(object sender, EventArgs e)
        {
            try
            {
                lblshelp.Visible = false;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);                    
                    StrAction = "Save";
                    cmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("FillGrid1");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);                        
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        CmbBDType.SelectedIndex = 0;
                        //CodeGen();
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    //if (new TimeSpan(06, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(14, 00, 0) >= DateTime.Now.TimeOfDay)
                    //{
                    //    ShiftCode = "001";
                    //    txtshift.Text = "I SHIFT";
                    //}
                    //else if (new TimeSpan(14, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(22, 00, 0) >= DateTime.Now.TimeOfDay)
                    //{
                    //    ShiftCode = "002";
                    //    txtshift.Text = "II SHIFT";
                    //}
                    //if (new TimeSpan(22, 01, 0) <= DateTime.Now.TimeOfDay && new TimeSpan(06, 00, 0) >= DateTime.Now.TimeOfDay)
                    //{
                    //    ShiftCode = "003";
                    //    txtshift.Text = "III SHIFT";
                    //}
                    txtbdtime.Text = SW.SWDateNow().ToString("HH:mm");

                    StrAction = "Save";
                    if (CmbBDType.Text == "Select" || CmbBDType.Text == "")
                    {
                        MessageBox.Show("Please Select the BreakDownType", SW.strCompanyName);
                        CmbBDType.Focus();
                        return;
                    }
                   // txtreqby.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName); ;
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }  
                }
                //else
                //{
                //    StrAction = "Update";
                //    CodeGen();
                //    txtreqby.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName); ;
                //}
                //if (txtEntryNo .Text == "")
                //{
                //    MessageBox.Show("Entry No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    txtEntryNo.Focus();
                //}
                //else if (TxtMaintenanceType.Text == "")
                //{
                //    MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMaintenanceType.Focus();
                //}
                else if (BtnSubmit.Text != "&Submit")
                {
                    StrAction = "Update";
                   // txtreqby.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName); ;
                    //if (SW.ChkReverseData("This Requisition No", "Tbl_MBDMaintainanceHD", "RequisitionNo", TxtLocCode.Text + "" + txtEntryNo.Text + "/" + txtAccYear, "", "", "BreakDown Maintenance") == false)
                    //{
                    //    return;
                    //}
                    //else
                   // {                        
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }                        
                    //}
                }
                //else
                //{                    
                //    if (SW.ValidateForm(this))
                //    {
                //        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //        {
                //            ChangeRecord(StrAction);
                //        }
                //    }                    
                //}
                
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntry.Clear();
                FillGrid("FillGrid");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdType.ColSel == 6)
                        {
                            FrmMacBrkReq_Activated("", e);
                            SW.SetFunctionalrights("Maintenance", "Break Down Requisition");                           
                            string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            txtEntryNo.Text = sps[0].Substring(sps[0].Length - 6, 6);
                            txtAccYear.Text = sps[1].ToString();
                            if (!SW.ChkReverseData("This Requisition No", "Tbl_MBDMaintainanceHD", "RequisitionNo", sp, "", "", "BreakDown Maintenance"))                            
                            {
                                //return;
                                BtnSubmit.Enabled = false;
                            }
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update"; 
                            DisplayHeaderTable(sp, "SelectHd");                           
                            tabControl1.SelectedTab = Add;                            
                            //SW.SWFormButtonStatus(this, "Update");
                            TxtLocCode.Focus();
                        }
                        else if (GrdType.ColSel == 7)
                        {
                            FrmMacBrkReq_Activated("", e);
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}
                            SW.SetFunctionalrights("Maintenance", "Break Down Requisition");
                            if (SW.ChkReverseData("This Requisition No", "Tbl_MBDMaintainanceHD", "RequisitionNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "BreakDown Maintenance"))
                            {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String DReqNo = Convert.ToString(GrdType[selectedRow, 1]);
                                string TempReqNo = SW.SWGet_Name("EntryNo", "Tbl_MacBrDownRequestHd", "EntryNo", DReqNo);
                                if (DReqNo == TempReqNo)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectMachBreakReq(Convert.ToString(GrdType[selectedRow, 1]), "Delete", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    SW.SWCntrlsClear(this);

                                    this.CurrentPageIndex = 1;
                                    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    cmbPageSize.SelectedIndex = 1;
                                    cmbPageSize.SelectedIndex = 0;
                                    FillGrid("FillGrid1");
                                    //CodeGen();
                                    SW.SWFormButtonStatus(this, "Save");
                                    TxtLocCode.Focus();
                                }
                                else
                                {
                                    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    this.CurrentPageIndex = 1;
                                    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    cmbPageSize.SelectedIndex = 1;
                                    cmbPageSize.SelectedIndex = 0;
                                    FillGrid("FillGrid1");
                                }
                            }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaintenanceType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
            }
        }

        private void TxtMaintenanceType_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtMaintenanceType_Enter(object sender, EventArgs e)
        {
            Label11.Visible = true;
        }

        private void TxtMaintenanceType_Leave(object sender, EventArgs e)
        {
            Label11.Visible = false;
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex = 1;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }  
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(TxtPageNo.Text, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                }

            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("FillGrid1");
                }
                else
                {
                    MessageBox.Show(" Maximum pages are " + this.TotalPage + "");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMachBreakReq("", "FillGrid", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }
        }

        private void cmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {

            groupBox1.Visible = true;
            CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntry.Text != "")
                {
                    GrdType.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectMachBreakReq(TxtSEntry.Text, "TextChanged", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType[i + 1, "EntryNo"] = dt.Rows[i]["EntryNo"].ToString();
                            GrdType[i + 1, "EntryDate"] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdType[i + 1, "MainCode"] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void TxtMaintenanceType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtmaccode_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if (StrAction == "Save")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtmaccode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblmachelp.Visible = true;
            } 
        }

        private void txtmaccode_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblmachelp.Visible = false;
            } 
        }

        private void txtmaccode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtmaccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);

                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtshift_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtshift_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
               lblshift.Visible = true;
            } 
        }

        private void txtshift_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
               lblshift.Visible = false;
            } 
        }

        private void txtshift_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtshift_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
            if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Shift");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.ShowDialog(this);

            }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void CmbBDType_SelectedValueChanged(object sender, EventArgs e)
        {
            txtnof.Focus();
        }

        private void txtbdtime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWTime(keyascii, txtbdtime);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremarks_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtnof_DoubleClick(object sender, EventArgs e)
        {
            //if ( (CmbBDType.SelectedIndex != 0))
            //{
            //    if (StrAction == "Save" || StrAction == "Update")
            //    {
            //        Callsearch("MainReason");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            ////else if (TxtMaintenanceType.Text == "")
            ////{
            ////    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            ////}
            //else if ((CmbBDType.SelectedIndex == 0) || (CmbBDType.Text != ""))
            //{
            //    MessageBox.Show("Please Select  Break Down Type", SW.strCompanyName);
            //}
        }

        private void txtnof_Enter(object sender, EventArgs e)
        {
            //if ((StrAction == "Save" || StrAction == "Update") && (CmbBDType.SelectedIndex != 0))
            //{
            //    label17.Visible = true;
            //} 
        }

        private void txtnof_Leave(object sender, EventArgs e)
        {
            //if (StrAction == "Save" || StrAction == "Update")
            //{
            //    label17.Visible = false;
            //}
        }

        private void txtnof_KeyDown(object sender, KeyEventArgs e)
        {
            //if ((CmbBDType.SelectedIndex != 0))
            //{
            //    if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("MainReason");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //}
            ////else if (TxtMaintenanceType.Text == "")
            ////{
            ////    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            ////}
            //else if ((CmbBDType.SelectedIndex == 0)||(CmbBDType.Text!=""))
            //{
            //    MessageBox.Show("Please Select  Break Down Type", SW.strCompanyName);
            //}
        }

        private void txtnof_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if ((CmbBDType.SelectedIndex != 0))
            //{
            //    if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("MainReason");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
            //        FrmV.ShowDialog(this);

            //    }
            //}
            //else if (TxtMaintenanceType.Text == "")
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
            //else if ((CmbBDType.SelectedIndex == 0) || (CmbBDType.Text != ""))
            //{
            //    MessageBox.Show("Please Select  Break Down Type", SW.strCompanyName);
            //}

            e.Handled = false;

        }

        private void txtbdtime_Leave(object sender, EventArgs e)
        {
            //if (txtbdtime.Text == "")
            //{
            //    MessageBox.Show("Break Down Time should not be empty", SW.strCompanyName);
            //    txtbdtime.Focus();
            //}
            //else 
            if (txtbdtime.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtbdtime.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtbdtime.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtbdtime.Clear();
                        txtbdtime.Focus();
                    }
                }
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void txtremarks_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(txtremarks, e);
            SW.DotValidate(txtremarks, e);
            SW.charValidate(txtremarks, e);
        }

        private void txtremarks_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtremarks, 7, 300, "Remarks");
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Break Down Requisition");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FillGrid("FillGrid1");
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");                    
                    CmbBDType.SelectedIndex = 0;
                    TxtLocCode.Focus();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdType);
            GrdType.Select(1, 1);
        }

        private void txtreqby_Enter(object sender, EventArgs e)
        {
            label21.Visible = true;
        }

        private void txtreqby_Leave(object sender, EventArgs e)
        {
            label21.Visible = false;
        }

        private void tabControl1_Selecting(object sender, TabControlCancelEventArgs e)
        {

        }

        private void LblS8_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {

        }
       
    }
}
