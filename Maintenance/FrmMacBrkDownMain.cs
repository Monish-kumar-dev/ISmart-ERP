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
    public partial class FrmMacBrkDownMain : Form
    {
        int _intIncNo;
        string StrAction, ErrorResult;
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        SqlConnection con;
        SqlDataReader TheReader;
        SqlCommand cmd;
        int Count = 0;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string FileExtension = "";
        string UplodeFile = "";
        private static string PrepEmpCode, AppEmpCode,MaintenCategory,ShiftCode, ItemCode, ReasonCode = "";        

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

        public FrmMacBrkDownMain()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_MBDMaintainanceHD", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
           // _intIncNo = SW.SWGetMaxCode("Tbl_MBDMaintainanceHD", "Inc_No", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            txtEntryNo.Text = "BM"+Convert.ToString(string.Format("{0:D4}", _intIncNo));
            txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            String UserCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", UserCode);
            //txtPreparedCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        }

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TotalDownTime()
        {
            if (((txtreqdate.Text != "") && (txtbdtime.Text != "")) && ((txtfdt.Text != "") && (txtft.Text != "")))
            {
                DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text) + " " + Convert.ToString(txtbdtime.Text));
                DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text) + " " + Convert.ToString(txtft.Text));
                
                TimeSpan t = FinalDate - ReqDate;
                Double Hours = t.TotalHours;
                
                String TotalHours = Convert.ToString(Hours);

                if (TotalHours.Contains(".") == true)
                {

                }
                else
                {
                    TotalHours = TotalHours + ".0";
                }
                
                string[] Hrs;
                Hrs = TotalHours.Split(".".ToCharArray());

                Double Mins = 0.00;
                Mins = (Convert.ToDouble("."+Hrs[1]) * 60);


                String Minutes = "";
                Double MM = 0.00;
                if ((Mins < 10) && (Mins >= 0))
                {
                    Minutes = "0" + Convert.ToString(Mins);
                    MM = Math.Round(Convert.ToDouble(Minutes), 0);
                    txttdt.Text = Hrs[0] + ":0" + MM;
                }
                else
                {
                    txttdt.Text = Hrs[0] + ":" + Math.Round(Mins, 0);
                }
                               
            }


            if (txttdt.Text != "")
            {
                string[] Hrs;
                String TotalHours =Convert.ToString(txttdt.Text);
                Hrs = TotalHours.Split(":".ToCharArray());


                Double Mins = 0.00;
                Mins = (Convert.ToDouble(Hrs[0]) * 60);
                Mins = Mins + (Convert.ToDouble(Hrs[1]));
                txtTotDownTimeMins.Text = Math.Round(Mins, 0).ToString();

            }


        }

        private void TotalDownTime1()
        {
            if (((txtreqdate.Text != "") && (txtbdtime.Text != "")) && ((txtsdt.Text != "") && (txtst.Text != "")))
            {
                DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text) + " " + Convert.ToString(txtbdtime.Text));
                DateTime FinalDate = DateTime.Parse(Convert.ToString(txtsdt.Text) + " " + Convert.ToString(txtst.Text));

                TimeSpan t = FinalDate - ReqDate;
                Double Hours = t.TotalHours;

                String TotalHours = Convert.ToString(Hours);

                if (TotalHours.Contains(".") == true)
                {

                }
                else
                {
                    TotalHours = TotalHours + ".0";
                }

                string[] Hrs;
                Hrs = TotalHours.Split(".".ToCharArray());

                Double Mins = 0.00;
                Mins = (Convert.ToDouble("." + Hrs[1]) * 60);


                String Minutes = "";
                Double MM = 0.00;
                if ((Mins < 10) && (Mins >= 0))
                {
                    Minutes = "0" + Convert.ToString(Mins);
                    MM = Math.Round(Convert.ToDouble(Minutes), 0);
                    txtwhrs.Text = Hrs[0] + ":0" + MM;
                }
                else
                {
                    txtwhrs.Text = Hrs[0] + ":" + Math.Round(Mins, 0);
                }

            }

        }

        private void CompareDownTime()
        {
            if (!string.IsNullOrEmpty(txttdt.Text))
            {
                String TotDownTime = txttdt.Text;
                if (txtwhfm.Text == "")
                {
                    txtwhfm.Text = "00:00";
                }
                if (txtwhrs.Text == "")
                {
                    txtwhrs.Text = "00:00";
                }
                String WHrsSpare = txtwhfm.Text;
                String WHrsMain = txtwhrs.Text;

                string[] WHrsSpareTime;
                WHrsSpareTime = WHrsSpare.Split(":".ToCharArray());

                string[] WHrsMainTime;
                WHrsMainTime = WHrsMain.Split(":".ToCharArray());

                string[] DownTime;
                DownTime = TotDownTime.Split(":".ToCharArray());

                Double Hours = 0.00;
                Hours = Convert.ToDouble(DownTime[0].ToString());

                Double SpareWHrs = 0.00;
                SpareWHrs = Convert.ToDouble(WHrsSpareTime[0].ToString());

                Double SpareMHrs = 0.00;
                SpareMHrs = Convert.ToDouble(WHrsMainTime[0].ToString());

                int TotDownMins = (Convert.ToInt32(DownTime[0].ToString()) * 60) + Convert.ToInt32(DownTime[1].ToString());

                int WMinsSpare = (Convert.ToInt32(WHrsSpareTime[0].ToString()) * 60) + Convert.ToInt32(WHrsSpareTime[1].ToString());

                int WMinsMain = (Convert.ToInt32(WHrsMainTime[0].ToString()) * 60) + Convert.ToInt32(WHrsMainTime[1].ToString());

                if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhrs.Text))) || (txtwhrs.Text != "0:00"))))
                {
                    if (WMinsSpare > TotDownMins)
                    {
                        MessageBox.Show("Waiting Hr(s) For Spares Should Not Greater than Total DownTime", SW.strCompanyName);
                        txtwhfm.Text = "00:00";
                    }

                }

                if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "0:00"))))
                {
                    if (WMinsMain > TotDownMins)
                    {
                        MessageBox.Show("Waiting Hr(s) For Maintainance Should Not Greater than Total DownTime", SW.strCompanyName);
                        txtwhrs.Text = "00:00";
                    }

                }

               if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "0:00"))))
                {
                    if (WMinsSpare + WMinsMain > TotDownMins)
                    {
                        MessageBox.Show("Sum Of Waiting Hr(s) For Spares and Maintainance Should Not Greater than Total DownTime", SW.strCompanyName);
                        txtwhfm.Text = "00:00";
                        txtwhrs.Text = "00:00";
                    }

                }
               if ((string.IsNullOrEmpty(txttdt.Text) || (txttdt.Text == "0:00")) || (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "00:00")) || ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "00:00"))))
                {
                    if (((string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text == "00:00")))
                    {
                        MessageBox.Show("Please Select Start.Date && Time", SW.strCompanyName);
                        txtsdt.Focus();
                    }
                    else if (string.IsNullOrEmpty(txtwhfm.Text))
                    {
                        txtwhfm.Text = "00:00";
                    }
                    else if (string.IsNullOrEmpty(txtwhrs.Text))
                    {
                        txtwhrs.Text = "00:00";
                    }

                }
            }
            //else if ((string.IsNullOrEmpty(txtsdt.Text)) && (string.IsNullOrEmpty(txtst.Text)))
            //{
            //    MessageBox.Show("Please Select Start.Date", SW.strCompanyName);
            //    txtsdt.Focus();
            //}
            //else if ((!string.IsNullOrEmpty(txtsdt.Text)) && (string.IsNullOrEmpty(txtst.Text)))
            //{
            //    MessageBox.Show("Please Select Start Time", SW.strCompanyName);
            //    txtsdt.Focus();
            //}
            //else if (((!string.IsNullOrEmpty(txtsdt.Text)) && (!string.IsNullOrEmpty(txtst.Text))) && (((string.IsNullOrEmpty(txtfdt.Text)) && (string.IsNullOrEmpty(txtft.Text)))))
            //{
            //    MessageBox.Show(" Please Select Final Date", SW.strCompanyName);
            //    txtsdt.Focus();
            //}
            //else if (((!string.IsNullOrEmpty(txtsdt.Text)) && (!string.IsNullOrEmpty(txtst.Text))) && (((!string.IsNullOrEmpty(txtfdt.Text)) && (string.IsNullOrEmpty(txtft.Text)))))
            //{
            //    MessageBox.Show(" Please Select Final Time", SW.strCompanyName);
            //    txtsdt.Focus();
            //}
                               
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SpareCode", typeof(string)));            
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Cost", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            if (StrAction == "Save")
            {
                CodeGen();
                if (SW.ChkRepeatData("Tbl_MBDMaintainanceHD", "EntryNo", com.ToString()) == false)
                {
                    return;
                }
            }
            else if (StrAction == "Update")
            {
                _intIncNo = Convert.ToInt32(txtEntryNo.Text.Substring(2,4));
            }
            for (int i = 1; i < MBDGrid.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = com;
                DRow["SpareCode"] = Convert.ToString(MBDGrid[i, "SpareCode"]);
                DRow["Qty"] = Convert.ToString(MBDGrid[i, "Qty"]);
                DRow["Rate"] = Convert.ToString(MBDGrid[i, "Rate"]);
                DRow["Cost"] = Convert.ToString(MBDGrid[i, "Cost"]);
                DRow["Remarks"] = Convert.ToString(MBDGrid[i, "Remarks"]);
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String FlagClosed;
            if (chkclose.Checked == true)
            {
                FlagClosed = "1";
            }
            else
            {
                FlagClosed = "0";
            }
            String Code=SW.SWGet_Name("EmployeeCode","Tbl_employeemaster","EmployeeName",TXtrequest.Text);
            DtInsert = BL.MachBreakConf(TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text, Convert.ToString(_intIncNo), txtEntryDt.Text,
            txtreqno.Text,txtsdt.Text, txtst.Text, txtfdt.Text, txtft.Text, "", txtshr.Text, txtwhrs.Text, txtwhfm.Text, txttdt.Text, txtcoraction.Text,
            txtremarks.Text, txtPreparedCode.Text, txtappby.Text, txtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, 
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),txtpreventive.Text,TxtTotAmtSpare.Text,FlagClosed.ToString(), FlagType,
            DtAllocate, TxtUnitType.Text, txtmaccode.Text, MaintenCategory, TxtLocCode.Text, TxtSampleQty.Text, Code, txtcategory.Text,TxtCert1.Text,TxtCert2.Text,TxtCert3.Text,TxtCert4.Text,TxtCert5.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Convert.ToString(TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                string CorAction = txtcoraction.Text; string PreparedBy = txtprepareby.Text; string MAcName = txtmacname.Text; string Bdtime =txtServiceMins.Text; string NoOf = txtnof.Text;
                string TotDowntimeMins = txtTotDownTimeMins.Text;
                com = TxtLocCode.Text + "" + txtEntryNo.Text + '/' + txtAccYear.Text;

                DtData.Rows.Clear();
                MBDGrid.Rows.Count = 1;
                MBDGrid.Rows.Count = 2;
                SW.SWCntrlsClear(this);
               
               // SendSMS("8939159810", txtcoraction.Text, Convert.ToString(com), Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), "9626843007", txtprepareby.Text, "9626843007", txtmacname.Text, txtbdtime.Text, txtnof.Text);
                //SendSMS("8939159810", CorAction, Convert.ToString(com), Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), "9626843007", PreparedBy, "9626843007", MAcName, TotDowntimeMins, NoOf);
                
                 SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid1");                
                ClearText();
                txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //txtwhfm.Text = "00:00";
                //txtwhrs.Text = "00:00";
                TxtLocCode.Focus();
                String UserCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", UserCode);
                txtPreparedCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private string SendSMS(string Mobile, string ActionTaken, string EnquiryNo, string DealerName, string DealerPhoneNo, string ClosedBy, string DistributorPhNo, string Machine, string BDTime, string BDReason)
        {

            Mobile = "9003003838,7639798874,9003003837,9003003833,9884013421,8939979894,8939979893,9944947540";

            //Mobile = "9500181292,8939159810,8610114328,9597535368";   
        

            String Msg = " MWR Closed \n Machine :" + Machine + "\n MWR No:" + EnquiryNo + " \n Closed By :  " + ClosedBy + "\n B/D Mins : " + BDTime + "\n B/D Reason : " + BDReason + "\n Action Taken : " + ActionTaken + "";
   
            // String Msg1 = "Dear " + DealerName + ", your New Order No " + EnquiryNo + " for movie:" + MovieName + "-" + Nos + " Nos, To " + CustomerName + "(" + Mobile + ")" + " at No: " + CustAddress;
            ///  Uri objURI = new Uri("http://dnd.justel.in/httpapi/v1/sendsms?api-token=p(cgitrz.,q2b_s*oakxjdw6nmu405973ehvfy)8&numbers=" + Mobile + "&route=2&message=" + Msg + "&sender=Ghomam");
            //  Uri objURI = new Uri("http://dnd.justel.in/httpapi/v1/sendsms?api-token=mw94h2v7kfnz6_rip),t51sbl(e0c8.gqjy3odxu&numbers=" + Mobile + "&route=2&message=" + Msg + "&sender=IHDIND");
              
            //Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymyutech&password=Cymtech@123&to=" + Mobile + "&sender=CYMYUT&message=" + Msg + "");

            // 25-04-19 Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymyutech&password=Cymtech@123&to=" + Mobile + "&sender=CYMTEC&message=" + Msg + "");

            Uri objURI = new Uri("http://hpsms.dial4sms.com/api/web2sms.php?username=cymtecds&password=Ring$2019&to=" + Mobile + "&sender=CYMTEC&message=" + Msg + "");
               
            
            WebRequest objWebRequest = WebRequest.Create(objURI);
            WebResponse objWebResponse = objWebRequest.GetResponse();
            System.IO.Stream objStream = objWebResponse.GetResponseStream();
            StreamReader objStreamReader = new StreamReader(objStream);
            string strHTML = objStreamReader.ReadToEnd();
            //Uri objURI1;
            //if (DealerPhoneNo == "")
            //{
            //    objURI1 = new Uri("--http://dnd.justel.in/httpapi/v1/sendsms?api-token=p(cgitrz.,q2b_s*oakxjdw6nmu405973ehvfy)8&numbers=" + DistributorPhNo + "&route=2&message=" + Msg + "&sender=Ghomam");
            //}
            //else
            //{
            //    objURI1 = new Uri("--http://dnd.justel.in/httpapi/v1/sendsms?api-token=p(cgitrz.,q2b_s*oakxjdw6nmu405973ehvfy)8&numbers=" + DealerPhoneNo + "&route=2&message=" + Msg + "SMS&sender=Ghomam");
            //}

            //WebRequest objWebRequest1 = WebRequest.Create(objURI1);
            //WebResponse objWebResponse1 = objWebRequest1.GetResponse();
            //System.IO.Stream objStream1 = objWebResponse1.GetResponseStream();
            //StreamReader objStreamReader1 = new StreamReader(objStream1);
            //string strHTML1 = objStreamReader1.ReadToEnd();
            MessageBox.Show("Message Send Successfully");

            return strHTML;
           // return strHTML1;
        }

        private void ClearText()
        {
            TxtMaintenanceType.Clear(); txtreqno.Clear(); txtmaccode.Clear(); txtnof.Clear();txtEntryDt.Clear();txtreqdate.Clear();txtshift.Clear();txtbdtime.Clear();
            txtmacname.Clear();txtsdt.Clear();txtfdt.Clear();txtshr.Clear();txtwhfm.Clear();txtwhrs.Clear();txtft.Clear();txtst.Clear();txtft.Clear();txttdt.Clear();txtcoraction.Clear();txtpreventive.Clear();
            txtremarks.Clear();txtprepareby.Clear();txtappby.Clear();
            TxtLocCode.Clear(); TxtLocName.Clear();
            txtEntryNo.Clear();
            txtAccYear.Clear();

        }
        private void digit()
        {
            if (txtst.Text == "")
            {
                txtst.Text = "0:00";
            }
            if (txtft.Text == "")
            {
                txtft.Text = "0:00";
            }
            if (txtshr.Text == "")
            {
                txtshr.Text = "0:00";
            }
            if (txtwhfm.Text == "")
            {
                txtwhfm.Text = "0:00";
            }
            if (txtwhrs.Text == "")
            {
                txtwhrs.Text = "0:00";
            }
            if (TxtTotAmtSpare.Text == "")
            {
                TxtTotAmtSpare.Text = "0.00";
            }

            if (txtTotDownTimeMins.Text == "")
            {
                txtTotDownTimeMins.Text = "0.00";
            }

            if (txtServiceMins.Text == "")
            {
                txtServiceMins.Text = "0.00";
            }

            for (int i = 1; i < MBDGrid.Rows.Count - 1; i++)
            {
                if (Convert.ToString(MBDGrid[i, 3]) == "")
                {
                    MBDGrid[i, 3] = "0.00";
                }
                if (Convert.ToString(MBDGrid[i, 4]) == "")
                {
                    MBDGrid[i, 4] = "0.00";
                }
                if (Convert.ToString(MBDGrid[i, 5]) == "")
                {
                    MBDGrid[i, 5] = "0.00";
                }

            }
        }

        private void FillGrid(String Event)
        {
            try
            {
                GrdMacBreak.Rows.Count = 1;
                con = SW.SwotConnection();
                con.Open();
                DataTable dt = new DataTable();
                if (Event == "FillGrid1")
                {
                    dt = BL.selectMachBreakConf("", "FillGrid1", CurrentPageIndex.ToString(), cmbPageSize.Text);
                }
                else if (Event == "FillGrid")
                {
                    dt = BL.selectMachBreakConf("", "FillGrid", "", "");
                }
                else
                {
                    dt = BL.selectMachBreakConf("EntryNo", "FillGrid", "", "");
                }
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMacBreak.Rows.Add();
                    GrdMacBreak[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdMacBreak[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                    GrdMacBreak[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdMacBreak[i + 1, 3] = dt.Rows[i]["RequisitionNo"].ToString();
                    GrdMacBreak[i + 1, 4] = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[i]["RequisitionNo"].ToString())).ToString("dd/MM/yyyy");
                    GrdMacBreak[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                   // GrdMacBreak[i + 1, 6] = dt.Rows[i]["ItemName"].ToString();
                    GrdMacBreak[i + 1, 6] = Convert.ToString(SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dt.Rows[i]["ItemCode"].ToString()));
                        //SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());


                
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Stringcheck()
        {
            for (int i = 0; i < MBDGrid.Rows.Count - 1; i++)
            {
                if (Convert.ToString(MBDGrid[i + 1, 3]) == "")
                {
                    MBDGrid[i + 1, 3] = "0.00";
                }
                if (Convert.ToString(MBDGrid[i + 1, 4]) == "")
                {
                    MBDGrid[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(MBDGrid[i + 1, 5]) == "")
                {
                    MBDGrid[i + 1, 5] = "0.00";
                }

            }
        }

        private void TotAmtSpare()
        {
            if ((StrAction == "Save") || (StrAction == "Update"))
            {
                double _Qty, _Rate, _Amount, TotalAmt;
                TotalAmt = 0; ;
                int selectedRow = MBDGrid.Row;
                if (MBDGrid.Rows.Count >= 2)

                {
                    String a = Convert.ToString(MBDGrid[selectedRow, 3]);
                    String b =  Convert.ToString(MBDGrid[selectedRow, 3]);

                    if ((MBDGrid[selectedRow, 1] != "") && (MBDGrid[selectedRow, 2] != ""))                    
                    {
                        if ((MBDGrid[selectedRow, 3] != "") && (MBDGrid[selectedRow, 4] != ""))
                        {
                            for (int i = 1; i <= MBDGrid.Rows.Count-1; i++)
                            {
                                _Qty = Convert.ToDouble(MBDGrid[i, 3]);
                                _Rate = Convert.ToDouble(MBDGrid[i, 4]);
                                MBDGrid[i, 5] = _Qty * _Rate;
                                _Amount = Convert.ToDouble(MBDGrid[i, 5]);
                                TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                            }
                        }
                    }
                }
                TxtTotAmtSpare.Text = (TotalAmt.ToString());
            }                              
        }

       
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "MainRequest":
                        txtreqno.Text = FrmViewNew.listvar;
                        txtreqdate.Text =Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        //txtmaccode.Text = FrmViewNew.ListSubVar1;
                        txtmacname.Text = FrmViewNew.ListSubVar1;
                        txtmaccode.Text = SW.SWGet_Name("ItemCode", "Tbl_MaintainMachineHd", "ItemName", FrmViewNew.ListSubVar1);
                        txtcategory.Text = SW.SWGet_Name("Category", "Tbl_MacBrDownRequestHd", "EntryNo", FrmViewNew.listvar);
                        String RequestCode= SW.SWGet_Name("RequestedBy", "Tbl_MacBrDownRequestHd", "EntryNo", FrmViewNew.listvar);
                        TXtrequest.Text = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", RequestCode); 
                        DataTable dt = new DataTable();
                        dt = BL.SelectMachBreakReq(txtreqno.Text, "SelectHd", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            txtmacname.Text = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                            //ReasonCode = dt.Rows[0]["NatureOfFault"].ToString();
                            txtnof.Text = dt.Rows[0]["NatureOfFault"].ToString();
                            ShiftCode = dt.Rows[0]["Shift"].ToString();
                            txtshift.Text = SW.SWGet_Name("ShiftName", "Tbl_Shift", "ShiftCode", dt.Rows[0]["Shift"].ToString());                                                               
                            txtbdtime.Text =dt.Rows[0]["BDTime"].ToString();
                            PrepEmpCode = dt.Rows[0]["RequestedBy"].ToString();
                           // txtprepareby.Text = SW.SWGet_Name("UserName", "Tbl_LoginDetails", "EmployeeCode", dt.Rows[0]["RequestedBy"].ToString()); 
                            txtprepareby.Text = "";
                            String UserCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", UserCode);
                            txtPreparedCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);            
                        }
                        txtsdt.Focus();
                        break;
                    case "MBDRequest":
                        txtmaccode.Text = FrmViewNew.listvar;
                        txtmacname.Text = FrmViewNew.ListSubVar;
                        break;
                    case "AppName":
                        //AppEmpCode = FrmViewNew.listvar;
                        txtappby.Text = FrmViewNew.ListSubVar;
                        break;
                    case "PreName":
                        txtprepareby.Text = FrmViewNew.ListSubVar;
                        txtPreparedCode.Text = FrmViewNew.listvar;
                        break;
                    case "MaintenanceNo":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                    case "Spares":
                        int CurRow = MBDGrid.RowSel;
                        if (SW.SWFlexGridCheckReapted(MBDGrid, FrmViewNew.listvar, 1))
                        {
                            MBDGrid[CurRow, 1] = FrmViewNew.listvar;
                            MBDGrid[CurRow, 2] = FrmViewNew.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Spare Code Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(MBDGrid);
                        break;
                    case "Maintenance":                        
                        MaintenCategory = FrmViewNew.listvar;
                        TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDt(String EntryNo, String FlagType)
        {
            try
            {
                MBDGrid.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.selectMachBreakConf(EntryNo, "SelectDt", "", "");
                if (dt.Rows.Count > 0)
                {
                    MBDGrid.Rows.Count = 1;
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        MBDGrid.Rows.Add();
                        MBDGrid[i + 1, "SpareCode"] = dt.Rows[i]["SpareCode"].ToString();
                        MBDGrid[i + 1, "ItemName"] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["SpareCode"].ToString());
                        MBDGrid[i + 1, "Qty"] = SW.SWGet_Name("Qty", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[i]["SpareCode"].ToString());
                        MBDGrid[i + 1, "Rate"] = SW.SWGet_Name("Rate", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[i]["SpareCode"].ToString());
                        MBDGrid[i + 1, "Cost"] = SW.SWGet_Name("Cost", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[i]["SpareCode"].ToString());
                        MBDGrid[i + 1, 0] = dt.Rows[i]["SINO"].ToString();                        
                    }
                    SW.SWRowHeaderNocomp(MBDGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.selectMachBreakConf(EntryNo, "SelectHd", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtEntryDt.Text = "";
                    }
                    else
                    {
                        txtEntryDt.Text = (Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtreqno.Text = dt.Rows[0]["RequisitionNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtreqdate.Text = "";
                    }
                    else
                    {
                        txtreqdate.Text = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[0]["RequisitionNo"].ToString())).ToString("dd/MM/yyyy");
                    }
                    txtmaccode.Text = dt.Rows[0]["ItemCode"].ToString();
                    txtmacname.Text = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                    ShiftCode = SW.SWGet_Name("Shift", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[0]["RequisitionNo"].ToString());
                    txtshift.Text = SW.SWGet_Name("ShiftName", "Tbl_Shift", "ShiftCode", ShiftCode); 
                    txtbdtime.Text = Convert.ToDateTime(SW.SWGet_Name("BDTime", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[0]["RequisitionNo"].ToString())).ToString("HH:mm");
                    txtnof.Text = SW.SWGet_Name("NatureOfFault", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[0]["RequisitionNo"].ToString());
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtsdt.Text = "";
                    }
                    else
                    {
                        txtsdt.Text = Convert.ToDateTime(dt.Rows[0]["StartDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    txtst.Text = dt.Rows[0]["StartTime"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtfdt.Text = "";
                    }
                    else
                    {
                        txtfdt.Text = Convert.ToDateTime(dt.Rows[0]["FinalDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    txtft.Text = dt.Rows[0]["FinalTime"].ToString();                    
                    txtshr.Text = dt.Rows[0]["ServiceHours"].ToString();
                    txtwhfm.Text = dt.Rows[0]["WaitingHrsForSpares"].ToString();
                    txtwhrs.Text = dt.Rows[0]["WaitingHrsForMaintain"].ToString();
                    txttdt.Text = dt.Rows[0]["TotalDownTime"].ToString();
                    TxtTotAmtSpare.Text = dt.Rows[0]["TotalSpareCost"].ToString();
                    txtcoraction.Text = dt.Rows[0]["CorrectiveAction"].ToString();
                    txtpreventive.Text = dt.Rows[0]["PreventAction"].ToString();
                    txtremarks.Text = dt.Rows[0]["Remarks"].ToString();
                    PrepEmpCode = dt.Rows[0]["PreparedBy"].ToString();
                    AppEmpCode = dt.Rows[0]["ApprovedBy"].ToString();
                    txtPreparedCode.Text = dt.Rows[0]["PreparedBy"].ToString();
                    txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[0]["PreparedBy"].ToString());
                    txtappby.Text = SW.SWGet_Name("UserName", "Tbl_LoginDetails", "EmployeeCode", dt.Rows[0]["ApprovedBy"].ToString());                                           
                    MaintenCategory = dt.Rows[0]["MainCode"].ToString();
                    TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                    TxtSampleQty.Text = dt.Rows[0]["SampleQty"].ToString();
                    txtcategory.Text = dt.Rows[0]["Category"].ToString();
                    String RequestedBy = SW.SWGetTblFld("EmployeeName", "Tbl_employeemaster", "EmployeeCode", dt.Rows[0]["RequestedBy"].ToString(), "", "", "", "");
                    TXtrequest.Text = RequestedBy;
                    TxtCert1.Text = Convert.ToString(dt.Rows[0]["cert1"]);
                    TxtCert2.Text = Convert.ToString(dt.Rows[0]["Cert2"]);
                    TxtCert3.Text = Convert.ToString(dt.Rows[0]["Cert3"]);
                    TxtCert4.Text = Convert.ToString(dt.Rows[0]["Cert4"]);
                    TxtCert5.Text = Convert.ToString(dt.Rows[0]["Cert5"]);  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
       

        
        private void FrmMBDM_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNocomp(MBDGrid);
            SW.SWRowHeaderNocomp(GrdMacBreak);
            LblItemCode.Visible = true;            
            label24.Visible = false;
            TxtUnitType.Visible = false;
            SW.SWRowHeaderNocomp(MBDGrid);
            SW.SWRowHeaderNocomp(GrdMacBreak);
            SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid("FillGrid1");
            txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            MBDGrid.Cols[3].Editor = this.textBox1;
            MBDGrid.Cols[4].Editor = this.textBox2;
            //txtwhfm.Text = "00:00";
            //txtwhrs.Text = "00:00";
            TxtLocCode.Focus();
            String UserCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", UserCode);
            txtPreparedCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MainRequest":
                        SW.SWComSearch("BreakDownMainCallSearch", "MAchineBreakMaterialRequest", "MainRequest", MdlAuto.StrAccYear, "",TxtLocCode.Text, "", "", "", "", "", "");
                        break;    
                    case "AppName":
                        SW.SWComSearch("BreakDownMainCallSearch", "MAchineBreakEmployee", "AppName", "", "", "", "", "", "", "", "", "");
                        break;
                    case "PreName":
                        SW.SWComSearch("BreakDownMainCallSearch", "MAchineBreakPreEmployee", "PreName", "", "", "", "", "", "", "", "", "");
                        break;
                    case "MaintenanceNo":
                        SW.SWComSearch("BreakDownMainCallSearch", "MaintenanceNo", "MaintenanceNo", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Spares":
                        SW.SWComSearch("BreakDownMainCallSearch", "MAchineBreakItem", "Spares","", "", "", "", "", "", "", "", "");
                        break;
                    case "Maintenance":
                        SW.SWComSearch("BreakDownMainCallSearch", "MAchineBreakMainType", "Maintenance", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("BreakDownMainCallSearch", "BDMAINLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmaccode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtsdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save")&&(!string.IsNullOrEmpty(txtreqdate.Text)))
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtsdt);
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
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }          
        }

        private void txtfdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && (!string.IsNullOrEmpty(txtsdt.Text)))
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtfdt);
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
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

       

        private void txtentdate_KeyPress(object sender, KeyPressEventArgs e)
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
                            SW.SWDate(keyascii, txtEntryDt);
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

        private void txtfdt_Validated(object sender, EventArgs e)
        {           
            if (txtfdt.Text != "")
            {
                if (txtfdt.Text.Length < 10)
                {
                    SW.IsDate(txtfdt.Text);
                    txtfdt.Clear();
                    txtfdt.Focus();
                }
                if (StrAction == "Save")
                {
                    DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                    DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                    int result = DateTime.Compare(StartDate, FinalDate);
                    if (result > 0)
                    {
                        MessageBox.Show("Final Date Should Not Greater Than Requisition Date", SW.strCompanyName);
                        txtfdt.Clear();
                        txtfdt.Focus();
                    }
                }
            }
        }

        private void txtst_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtsdt.Text != "")
                    {
                        int keyascii = 0;
                        keyascii = Convert.ToInt32(e.KeyChar);
                        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                        {
                            if (SW.SWDateChar(keyascii) != 0)
                            {
                                e.Handled = true;
                                SW.SWTime(keyascii, txtst);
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
                    else
                    {
                        MessageBox.Show("Enter Start Date", SW.strCompanyName);
                        e.Handled = true;
                        txtsdt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            //string allow = "1234567890.\b";
            //if (allow.Contains(e.KeyChar.ToString()))
            //{

            //}
            //else
            //{
            //    e.Handled = true;
            //}
            
        }

        private void txttarg_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    DateTime stdate = DateTime.ParseExact(txtsdt.Text,"dd/MM/yyyy",null);
            //    DateTime tardate = DateTime.ParseExact(txttarg.Text,"dd/MM/yyyy", null);
            //    int diff;
            //    diff = DateTime.Compare(tardate, stdate);
            //    if (diff < 0)
            //    {
            //        MessageBox.Show("Invalid Date. Target Date should not be less than Start Date",SW.strCompanyName);
            //        if (StrAction == "New")
            //        {
            //            btnnew.Enabled = false;
            //        }
            //        else if (StrAction == "Edit")
            //        {
            //            btnedit.Enabled = false;
            //        }
            //        txttarg.Focus();
            //    }
            //    else
            //    {
            //        if (StrAction == "New")
            //        {
            //            btnnew.Enabled = true;
            //        }
            //        else if (StrAction == "Edit")
            //        {
            //            btnedit.Enabled = true;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        private void txtappby_KeyDown(object sender, KeyEventArgs e)
        {
            
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("AppName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            
            e.Handled = true;
        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            //if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction=="DELETE")
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("EntryNum");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            //        FrmV.Show(this);
            //    }
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //}
            //e.Handled = true;
        }

        private void txtbdtime_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtft_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtst.Text != "")
                    {
                        if (txtfdt.Text != "")
                        {
                            int keyascii = 0;
                            keyascii = Convert.ToInt32(e.KeyChar);
                            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                            {
                                if (SW.SWDateChar(keyascii) != 0)
                                {
                                    e.Handled = true;
                                    SW.SWTime(keyascii, txtft);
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
                        else
                        {
                            MessageBox.Show("Enter Fianl Date",SW.strCompanyName);
                            e.Handled = true;
                            txtfdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Start Time",SW.strCompanyName);
                        e.Handled = true;
                        txtst.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtshr_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtwhfm_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtst.Text != "")
                    {
                        if (txtft.Text != "")
                        {
                            int keyascii = 0;
                            keyascii = Convert.ToInt32(e.KeyChar);
                            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                            {
                                if (SW.SWDateChar(keyascii) != 0)
                                {
                                    e.Handled = true;
                                    SW.SWTime(keyascii, txtwhfm);
                                }                                
                            }
                            else
                            {
                                e.Handled = false;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Final Time", SW.strCompanyName);
                            e.Handled = true;
                            txtft.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Start Time", SW.strCompanyName);
                        e.Handled = true;
                        txtst.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtwhrs_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (txtst.Text != "")
                    {
                        if (txtft.Text != "")
                        {
                            int keyascii = 0;
                            keyascii = Convert.ToInt32(e.KeyChar);
                            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                            {
                                if (SW.SWDateChar(keyascii) != 0)
                                {
                                    e.Handled = true;
                                    SW.SWTime(keyascii, txtwhrs);
                                }                                
                            }
                            else
                            {
                                e.Handled = false;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Final Time", SW.strCompanyName);
                            e.Handled = true;
                            txtft.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Start Time", SW.strCompanyName);
                        e.Handled = true;
                        txtst.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtft_Validated(object sender, EventArgs e)
        {
            try   
            {
                //if (txtft.Text == "")
                //{
                //    MessageBox.Show("Final Time should not be empty",SW.strCompanyName);
                //    txtft.Focus();
                //}
                //else 
                if (txtst.Text != "")
                {                    
                    if (((txtst.Text != "") && (txtsdt.Text != "")) && ((txtfdt.Text != "") && (txtft.Text != "")))
                    {
                        DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text)+" "+Convert.ToString(txtst.Text));
                        DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text)+" "+Convert.ToString(txtft.Text));

                        TimeSpan t = FinalDate - StartDate;
                        Double Hours = t.TotalHours;

                        String TotalHours = Convert.ToString(Hours);

                        if (TotalHours.Contains(".") == true)
                        {

                        }
                        else
                        {
                            TotalHours = TotalHours + ".0";
                        }
                                                 
                        string []Hrs;
                        Hrs= TotalHours.Split(".".ToCharArray());


                        Double Mins = 0.00;
                        Mins = (Convert.ToDouble("." + Hrs[1]) * 60);
                        String Minutes = "";
                        Double MM = 0.00;
                        if ((Mins < 10) && (Mins >= 0))
                        {
                            Minutes = "0" + Convert.ToString(Mins);
                            MM = Math.Round(Convert.ToDouble(Minutes), 0);
                            txtshr.Text = Hrs[0] + ":0" + MM;
                        }
                        else
                        {
                            txtshr.Text = Hrs[0] + ":" + Math.Round(Mins, 0);
                        }
                                               
                        int result = DateTime.Compare(StartDate, FinalDate);
                        if (result == 0)
                        {
                            DateTime STime = Convert.ToDateTime(txtst.Text);

                            DateTime FTime = Convert.ToDateTime(txtft.Text);                            

                            int TimeResult = DateTime.Compare(STime, FTime);

                            if (TimeResult >= 0)
                            {
                                MessageBox.Show("EndTime Should Not Equal/Less Than StartTime", SW.strCompanyName);
                                txtft.Clear();
                                txtft.Focus();
                            }

                        }
                        TotalDownTime();
                        TotalDownTime1();
                    }

                }

                if (txtshr.Text != "")
                {
                    string[] Hrs;
                    String TotalHours = Convert.ToString(txtshr.Text);
                    Hrs = TotalHours.Split(":".ToCharArray());


                    Double Mins = 0.00;
                    Mins = (Convert.ToDouble(Hrs[0]) * 60);
                    Mins = Mins + (Convert.ToDouble(Hrs[1]));
                    txtServiceMins.Text = Math.Round(Mins,0).ToString();
             
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void txtwhrs_Validated(object sender, EventArgs e) 
        {
            try
            {                
                CompareDownTime();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void TxtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction=="DELETE")
            {
                Callsearch("EntryNum");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                FrmV.Show(this);
            }
        }

        private void txtreqno_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text=="&Submit")
            {
                if ((TxtLocCode.Text == ""))
                {
                    MessageBox.Show("Location Code  Should Not Be Empty", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                //else if ((TxtLocCode.Text == "") )
                //{
                //    MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                //    TxtLocCode.Focus();
                //}
                //else if ((TxtLocCode.Text != "") )
                //{
                //    MessageBox.Show("Maintenance Category Should Not Be Empty", SW.strCompanyName);
                //    TxtMaintenanceType.Focus();
                //}
                else
                {
                    Callsearch("MainRequest");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
            }
        }

        private void txtmaccode_DoubleClick(object sender, EventArgs e)
        {
        }

        private void txtappby_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("AppName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                FrmV.Show(this);
           
        }

        //private void MBDGrid_KeyUp(object sender, KeyEventArgs e)
        //{
        //    try
        //    {
        //        int i = 0;
        //        Double Total = 0.00;
        //        for (i = 1; i < MBDGrid.Rows.Count; i++)
        //        {
        //            Double ss;
        //            ss = Convert.ToDouble(MBDGrid.Rows[i].Cells[2].Value);
        //            Total = Total + ss;
        //        }
        //        txttsc.Text = Total.ToString("0.00");
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void MBDGrid_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
                
        //        {
        //            if (MBDGrid.CurrentCell.ColumnIndex == 0)
        //            {
        //                Callsearch("Spares");
        //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
        //                FrmV.Show(this);
        //                LblHelp.Visible = false;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void txtreqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {                
                if ((TxtLocCode.Text != ""))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if ((TxtLocCode.Text == "") )
                        {
                            MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                            TxtLocCode.Focus();
                        }
                        else if ((TxtLocCode.Text == "") )
                        {
                            MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                            TxtLocCode.Focus();
                        }
                        //else if ((TxtLocCode.Text != "") && (TxtMaintenanceType.Text == ""))
                        //{
                        //    MessageBox.Show("Maintenance Category Should Not Be Empty", SW.strCompanyName);
                        //    TxtMaintenanceType.Focus();
                        //}
                        else
                        {
                            Callsearch("MainRequest");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                
            }
        }

        private void txtmaccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtmacname_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtnof_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtshift_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtappby_KeyPress(object sender, KeyPressEventArgs e)
        {
                   
                Callsearch("AppName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                FrmV.Show(this);
                e.Handled = true;
            
            {
                e.Handled = true;
            }
        }

        private void txtremarks_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
        }

        private void txtprepareby_KeyPress(object sender, KeyPressEventArgs e)
        {
            Callsearch("PreName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            FrmV.Show(this);
            e.Handled = true;
            e.Handled = true;
        }

        private void txtreqdate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "DELETE")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtreqdate);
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


        private void MBDGrid_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (MBDGrid.ColSel == 5)
            {
                TotAmtSpare();
            }
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if ((StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction=="DELETE")&& e.KeyChar != (int)Keys.Escape && e.KeyChar!=(int)Keys.Enter)
            //{
            //    Callsearch("EntryNum");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //e.Handled = true;
        }

        private void TxtEntryNo_Enter(object sender, EventArgs e)
        {
            //if (StrAction == "Edit" || StrAction == "View" || StrAction == "UPDATE" || StrAction=="DELETE")
            //{
            //    SW.VisibleF1Hlp(LblS1, LblHelp, 0);
            //}
        }

        private void TxtEntryNo_Leave(object sender, EventArgs e)
        {
            //LblHelp.Visible = false;
        }

        private void txtreqno_Enter(object sender, EventArgs e)
        {
            if(BtnSubmit.Text=="&Submit")
            {
                label25.Visible = true;
            }
        }

        private void txtreqno_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void txtappby_Enter(object sender, EventArgs e)
        {
            
            {
                label26.Visible = true;
            }
        }

        private void txtappby_Leave(object sender, EventArgs e)
        {
            label26.Visible = false;
        }

        private void txttsc_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txttdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //private void MBDGrid_CellMouseLeave(object sender, DataGridViewCellEventArgs e)
        //{
        //    try
        //    {
        //        int i = 0;
        //        Double Total = 0.00;
        //        for (i = 0; i < MBDGrid.RowCount - 1; i++)
        //        {
        //            Double ss;
        //            ss = Convert.ToDouble(MBDGrid.Rows[i].Cells[2].Value);
        //            Total = Total + ss;
        //        }
        //        txttsc.Text = Total.ToString("0.00");
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtreqdate.Text != "")
                {
                    txtsdt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                }
                else
                {
                    MessageBox.Show("Requisition Date should not be empty", SW.strCompanyName);
                    txtreqdate.Focus();
                }
               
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
                if (!string.IsNullOrEmpty(txtsdt.Text))
                {
                    txtfdt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                    txtfdt.Focus();
                }
                else
                {
                    MessageBox.Show("Start Date should not be empty", SW.strCompanyName);
                    txtsdt.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }
      
        private void FrmMacBrkDownMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void txtprepareby_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PreName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                FrmV.Show(this);
            }
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtshift_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtbdtime_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtst_Validated(object sender, EventArgs e)
        {
            if (txtst.Text != "")
            {
                DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                int result = DateTime.Compare(ReqDate, StartDate);
                if (result == 0)
                {
                    DateTime BDTime = Convert.ToDateTime(txtbdtime.Text);

                    DateTime STime = Convert.ToDateTime(txtst.Text);

                    int TimeResult = DateTime.Compare(BDTime, STime);

                    if (TimeResult >= 1)
                    {
                        MessageBox.Show("StartTime Should Not Less Than BreakDown Time", SW.strCompanyName);
                        txtst.Clear();
                        txtst.Focus();
                    }

                }
                TotalDownTime1();
            }

            if (txtshr.Text != "")
            {
                string[] Hrs;
                String TotalHours = Convert.ToString(txtshr.Text);
                Hrs = TotalHours.Split(":".ToCharArray());


                Double Mins = 0.00;
                Mins = (Convert.ToDouble(Hrs[0]) * 60);
                Mins = Mins + (Convert.ToDouble(Hrs[1]));
                txtServiceMins.Text = Math.Round(Mins, 0).ToString();

            }


        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
            //if (txtsdt.Text == "")
            //{
            //    MessageBox.Show("Start Date Cannot be empty");
            //    txtsdt.Focus();
            //}
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (txtfdt.Text == "")
            {
                MessageBox.Show("Final Date should not be empty", SW.strCompanyName);
                txtfdt.Focus();
            }            
            else
            {
                try
                {
                    int diff;
                    DateTime stdate = DateTime.ParseExact(txtsdt.Text, "dd/MM/yyyy", null);
                    DateTime endate = DateTime.ParseExact(txtfdt.Text, "dd/MM/yyyy", null);
                    diff = DateTime.Compare(endate, stdate);
                    if (diff < 0)
                    {
                        MessageBox.Show("Invalid Date. Final Date should not be less than Start Date", SW.strCompanyName);
                       
                        txtfdt.Focus();
                    }  
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.ToString());
                }
            } 

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (txtsdt.Text == "")
            {
                MessageBox.Show("Start Date should not be empty", SW.strCompanyName);
                txtsdt.Focus();
            }
            if (txtsdt.Text != "")
            {
                if (txtsdt.Text.Length < 10)
                {
                    SW.IsDate(txtsdt.Text);
                    txtsdt.Clear();
                    txtsdt.Focus();
                }
                if (StrAction == "Save")
                {
                    if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (!String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                            int SResult = DateTime.Compare(FinalDate, StartDate);
                            if (SResult < 0)
                            {
                                MessageBox.Show("Start Date Should Not Greater Than Final Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Requisition No", SW.strCompanyName);
                        txtreqdate.Focus();
                    }
                    //if (txtreqdate.Text != "")
                    //{
                    //DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                    //DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                    //int result = DateTime.Compare(ReqDate, StartDate);
                    //if (result >= 1)
                    //{
                    //    MessageBox.Show("Start Date Should Not Less Than Reqisition Date", SW.strCompanyName);
                    //    txtsdt.Clear();
                    //    txtsdt.Focus();
                    //}
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please Select Reqisition Date",SW.strCompanyName);
                    //    txtreqdate.Focus();
                    //}
                }
            }
        }

        private void txtremarks_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void DTPE_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE")
                {
                    txtEntryDt.Text = Convert.ToDateTime(DTPE.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtEntryDt_Enter(object sender, EventArgs e)
        {
            if (StrAction == "New" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "ADD" || StrAction=="DELETE")
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
            }
        }

        private void txtEntryDt_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (txtEntryDt.Text.Length < 10)
            {
                SW.IsDate(txtEntryDt.Text);
                txtEntryDt.Clear();
                txtEntryDt.Focus();
            }
        }

        private void txtreqdate_Enter(object sender, EventArgs e)
        {
            if (StrAction == "New" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "ADD" || StrAction == "DELETE")
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
            }
        }

        private void txtreqdate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (txtreqdate.Text != "")
            {
                if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(txtEntryDt.Text), Convert.ToDateTime(txtreqdate.Text),"Entry Date") == false)
                {
                    txtreqdate.Text = "";
                    txtreqdate.Focus();
                }
            }
        }

        private void txtmacname_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtnof_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtsdt_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (txtreqdate.Text == "")
                {
                    MessageBox.Show("Please Select  Requisition No", SW.strCompanyName);
                    txtreqno.Focus();
                }
                else
                {
                    SW.VisibleF1Hlp(LblS7, LblDate, 0);
                }
            }
        }

        private void txtsdt_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (txtsdt.Text != "")
            {
                if (txtsdt.Text.Length < 10)
                {
                    SW.IsDate(txtsdt.Text);
                    txtsdt.Clear();
                    txtsdt.Focus();
                }
                if (StrAction == "Save")
                {
                    //if (!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text)))
                    //{
                    //    if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                    //    {
                    //        DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                    //        DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                    //        int result = DateTime.Compare(ReqDate, StartDate);
                    //        if (result >= 1)
                    //        {
                    //            MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                    //            txtsdt.Clear();
                    //            txtsdt.Focus();
                    //        }
                    //    }
                    //    else
                    //    {
                    //        MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                    //        txtsdt.Focus();
                    //    }
                    //}
                    if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (!String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                            int SResult = DateTime.Compare(FinalDate, StartDate);
                            if (SResult < 0)
                            {
                                MessageBox.Show("Start Date Should Not Greater Than Final Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Requisition No", SW.strCompanyName);
                        txtreqno.Focus();
                    }
                }                
            }
        }

        private void txtfdt_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                SW.VisibleF1Hlp(LblS7, LblDate, 0);
            }
        }

        private void txtfdt_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;
            if (txtfdt.Text != "")
            {
                if (txtfdt.Text.Length < 10)
                {
                    SW.IsDate(txtfdt.Text);
                    txtfdt.Clear();
                    txtfdt.Focus();
                }
                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(txtsdt.Text))
                    {
                    DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                    DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));                    
                    int result = DateTime.Compare(StartDate, FinalDate);
                    if (result >0)
                    {                        
                        MessageBox.Show("Final Date Should Not Greater Than Requisition Date", SW.strCompanyName);
                        txtfdt.Clear();
                        txtfdt.Focus();
                    }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Start Date",SW.strCompanyName);
                        txtsdt.Focus();
                    }
                }
            }

        }

        private void txttarg_Enter(object sender, EventArgs e)
        {
            if (StrAction == "New" || StrAction == "Edit" || StrAction == "UPDATE" || StrAction == "ADD" || StrAction == "DELETE")
            {
                SW.VisibleF1Hlp(LblS7, LblDate, 0);
            }
        }        

        private void txtshr_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtshr_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtEntryNo_Validated(object sender, EventArgs e)
        {
            //if (txtEntryNo.Text != "")
            //{
            //    if (StrAction == "New")
            //    {
            //        if (SW.ChkRepeatData("Tbl_MBDMaintainanceHD", "EntryNo", txtEntryNo.Text + "/" + txtAccYear.Text) == false)
            //        {
            //            txtEntryNo.Text = "";
            //            txtEntryNo.Focus();
            //        }
            //    }
            //}
        }

        //private void MBDGrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        //{
        //    SW.SWRowHeaderNo(MBDGrid);
        //}

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "New" || StrAction == "ADD" || StrAction == "Edit" || StrAction == "UPDATE")
                {
                    txtreqdate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtwhfm_Validated(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(txttdt.Text))
                {
                    String TotDownTime = txttdt.Text;
                    if (txtwhfm.Text == "")
                    {
                        txtwhfm.Text = "00:00";
                    }
                    if ((!string.IsNullOrEmpty(txtwhfm.Text) || txtwhfm.Text != "00:00") && ((string.IsNullOrEmpty(txtwhrs.Text) || txtwhrs.Text == "00:00")))
                    {
                    String WHrsSpare = txtwhfm.Text;

                    string[] WHrsSpareTime;
                    WHrsSpareTime = WHrsSpare.Split(":".ToCharArray());       

                    string[] DownTime;
                    DownTime = TotDownTime.Split(":".ToCharArray());

                    Double Hours = 0.00;
                    Hours = Convert.ToDouble(DownTime[0].ToString());

                    Double SpareWHrs = 0.00;
                    SpareWHrs = Convert.ToDouble(WHrsSpareTime[0].ToString());                    

                    int TotDownMins = (Convert.ToInt32(DownTime[0].ToString()) * 60) + Convert.ToInt32(DownTime[1].ToString());

                    int WMinsSpare = (Convert.ToInt32(WHrsSpareTime[0].ToString()) * 60) + Convert.ToInt32(WHrsSpareTime[1].ToString());                   

                    if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "00:00"))))
                    {
                        if (WMinsSpare > TotDownMins)
                        {
                            MessageBox.Show("Waiting Hr(s) For Spares Should Not Greater than Total DownTime", SW.strCompanyName);
                            txtwhfm.Text = "00:00";
                            txtwhfm.Focus();
                        }

                    }                                      
                    if ((string.IsNullOrEmpty(txttdt.Text) || (txttdt.Text == "0:00")) || (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "00:00"))))
                    {
                        if (((string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text == "0:00")))
                        {                            
                            MessageBox.Show("Please Select Start.Date && Time", SW.strCompanyName);
                            txtsdt.Focus();
                        }                                               

                    }
                    }
                    else if ((!string.IsNullOrEmpty(txtwhfm.Text) || txtwhfm.Text != "00:00") && ((!string.IsNullOrEmpty(txtwhrs.Text) || txtwhrs.Text != "00:00")))
                    {                        
                        if (txtwhfm.Text == "")
                        {
                            txtwhfm.Text = "00:00";
                        }
                        if (txtwhrs.Text == "")
                        {
                            txtwhrs.Text = "00:00";
                        }
                        String WHrsSpare = txtwhfm.Text;
                        String WHrsMain = txtwhrs.Text;

                        string[] WHrsSpareTime;
                        WHrsSpareTime = WHrsSpare.Split(":".ToCharArray());

                        string[] WHrsMainTime;
                        WHrsMainTime = WHrsMain.Split(":".ToCharArray());

                        string[] DownTime;
                        DownTime = TotDownTime.Split(":".ToCharArray());

                        Double Hours = 0.00;
                        Hours = Convert.ToDouble(DownTime[0].ToString());

                        Double SpareWHrs = 0.00;
                        SpareWHrs = Convert.ToDouble(WHrsSpareTime[0].ToString());

                        Double SpareMHrs = 0.00;
                        SpareMHrs = Convert.ToDouble(WHrsMainTime[0].ToString());

                        int TotDownMins = (Convert.ToInt32(DownTime[0].ToString()) * 60) + Convert.ToInt32(DownTime[1].ToString());

                        int WMinsSpare = (Convert.ToInt32(WHrsSpareTime[0].ToString()) * 60) + Convert.ToInt32(WHrsSpareTime[1].ToString());

                        int WMinsMain = (Convert.ToInt32(WHrsMainTime[0].ToString()) * 60) + Convert.ToInt32(WHrsMainTime[1].ToString());

                        if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhrs.Text))) || (txtwhrs.Text != "0:00"))))
                        {
                            if (WMinsSpare > TotDownMins)
                            {
                                MessageBox.Show("Waiting Hr(s) For Spares Should Not Greater than Total DownTime", SW.strCompanyName);
                                txtwhfm.Text = "00:00";
                            }

                        }

                        if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "0:00"))))
                        {
                            if (WMinsMain > TotDownMins)
                            {
                                MessageBox.Show("Waiting Hr(s) For Maintainance Should Not Greater than Total DownTime", SW.strCompanyName);
                                txtwhrs.Text = "00:00";
                            }

                        }

                        if (((!string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text != "0:00")) && (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "0:00")) && ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "0:00"))))
                        {
                            if (WMinsSpare + WMinsMain > TotDownMins)
                            {
                                MessageBox.Show("Sum Of Waiting Hr(s) For Spares and Maintainance Should Not Greater than Total DownTime", SW.strCompanyName);
                                txtwhfm.Text = "00:00";
                                txtwhrs.Text = "00:00";
                            }

                        }
                        if ((string.IsNullOrEmpty(txttdt.Text) || (txttdt.Text == "0:00")) || (((!string.IsNullOrEmpty(txtwhfm.Text)) || (txtwhfm.Text != "00:00")) || ((!string.IsNullOrEmpty(txtwhrs.Text)) || (txtwhrs.Text != "00:00"))))
                        {
                            if (((string.IsNullOrEmpty(txttdt.Text)) || (txttdt.Text == "00:00")))
                            {
                                MessageBox.Show("Please Select Start.Date && Time", SW.strCompanyName);
                                txtsdt.Focus();
                            }
                            else if (string.IsNullOrEmpty(txtwhfm.Text))
                            {
                                txtwhfm.Text = "00:00";
                            }
                            else if(string.IsNullOrEmpty(txtwhrs.Text))
                            {
                                txtwhrs.Text = "00:00";
                            }
                        }
                    }
                }
                //else if ((string.IsNullOrEmpty(txtsdt.Text)) && (string.IsNullOrEmpty(txtst.Text)))
                //{
                //    MessageBox.Show("Please Select Start.Date", SW.strCompanyName);
                //    txtsdt.Focus();
                //}
                //else if ((!string.IsNullOrEmpty(txtsdt.Text)) && (string.IsNullOrEmpty(txtst.Text)))
                //{
                //    MessageBox.Show("Please Select Start Time", SW.strCompanyName);
                //    txtsdt.Focus();
                //}
                //else if (((!string.IsNullOrEmpty(txtsdt.Text)) && (!string.IsNullOrEmpty(txtst.Text))) && (((string.IsNullOrEmpty(txtfdt.Text)) && (string.IsNullOrEmpty(txtft.Text)))))
                //{
                //    MessageBox.Show(" Please Select Final Date", SW.strCompanyName);
                //    txtsdt.Focus();
                //}
                //else if (((!string.IsNullOrEmpty(txtsdt.Text)) && (!string.IsNullOrEmpty(txtst.Text))) && (((!string.IsNullOrEmpty(txtfdt.Text)) && (string.IsNullOrEmpty(txtft.Text)))))
                //{
                //    MessageBox.Show(" Please Select Final Time", SW.strCompanyName);
                //    txtsdt.Focus();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        
        private void FrmMacBrkDownMain_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }
       

        private void TbCtrlMachineBreak_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlMachineBreak.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);
                    //MBDGrid.Rows.Count = 1;
                    //MBDGrid.Rows.Count = 2;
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
                    //CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        MBDGrid.Rows.Count = 1;
                        MBDGrid.Rows.Count = 2;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        //txtwhfm.Text = "00:00";
                        //txtwhrs.Text = "00:00";
                        TxtLocCode.Focus();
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
                    StrAction = "Save";
                   /// txtprepareby.Text = PrepEmpCode;
                    //txtappby.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                    if (SW.ValidateForm(this))
                    {                       
                        DataTable dt = new DataTable();
                        dt = BL.SelectMSpare(txtmaccode.Text, "MacVsSpareCount", "", "", MaintenCategory);
                        if (dt.Rows.Count > 0)
                        {
                            int Count = Convert.ToInt32(dt.Rows[0]["Count"]);
                            if (Count > 0)
                            {
                                MBDGrid.Tag = "OOOOOO";
                            }
                            else
                            {
                                MBDGrid.Tag = "OOOOOO";
                            }

                        }
                        if (SW.SWFlxGridValidate(MBDGrid))
                        {
                            string str = txttdt.Text;
                            String Value = "";
                            int index = txttdt.Text.IndexOf(":");
                            str = str.Substring(0, index);
                            if (Convert.ToString(str) != "")
                            {
                                if (Convert.ToDouble(str) >=2)
                                {
                                    Value = TxtCert1.Text + TxtCert2.Text + TxtCert3.Text + TxtCert4.Text + TxtCert5.Text;
                                    if (Value == "")
                                    {
                                        MessageBox.Show("Attachment Should Not be Empty", SW.strCompanyName);
                                        PnlUpload.Visible = true;
                                        return;

                                    }
                                    if (TxtSampleQty.Text == "" || TxtSampleQty.Text == "0")
                                    {
                                        MessageBox.Show("Sample Tested Qty Should not be empty", SW.strCompanyName);
                                        TxtSampleQty.Focus();
                                        return;
                                    }
                                }

                            }
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                TotalDownTime();
                                TotalDownTime1();
                                CompareDownTime();
                                TotAmtSpare();
                                ChangeRecord(StrAction);
                            }
                        }
                    }                    
                }
                else
                {
                    StrAction = "Update";
                   // txtprepareby.Text = PrepEmpCode;
                    //txtappby.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(MBDGrid))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                TotalDownTime();
                                TotalDownTime1();
                                CompareDownTime();
                                TotAmtSpare();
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
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {            
            Callsearch("MaintenanceNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            FrmV.Show(this);           
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            labhelp.Visible = true;
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {            
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("MaintenanceNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                FrmV.Show(this);
            }
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }            
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {            
            Callsearch("MaintenanceNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            FrmV.Show(this);
            e.Handled = true;            
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            labhelp.Visible = false;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid("FillGrid");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMacBreak_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }


        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void MBDGrid_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if ((MBDGrid.MouseCol > 0) && (MBDGrid.MouseRow > 0))
                {
                    if (MBDGrid.ColSel == 1)
                    {
                        if(txtmaccode.Text!="")
                        {
                        Callsearch("Spares");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                        FrmV.Show(this);
                        LblHelp.Visible = false;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MBDGrid_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                }
                if (e.KeyCode == Keys.F2)
                {
                    LblDelRow.Visible = true;
                    if (MBDGrid.Rows.Count > 1)
                    {
                        SW.C1RowDelete(MBDGrid);
                        SW.SWRowHeaderNocomp(MBDGrid);
                    }
                }
                if (MBDGrid.ColSel == 3)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = MBDGrid.RowSel;
                        int Col = MBDGrid.ColSel;
                        MBDGrid.Clear(ClearFlags.Content, Row, Col);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(MBDGrid);
                    SW.SWRowHeaderNocomp(MBDGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(MBDGrid, MBDGrid.Cols.Count, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (MBDGrid.ColSel == 1)
                    {
                        if (txtmaccode.Text != "")
                        {
                            Callsearch("Spares");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                            FrmV.Show(this);
                            LblHelp.Visible = false;
                        }
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MBDGrid_Enter(object sender, EventArgs e)
        {
            if (MBDGrid.ColSel == 1)
            {
               LblHelp1.Visible = true;
            }
            else
            {
               LblHelp1.Visible = false;
            }
            if (MBDGrid.Rows.Count > 1)
            {
                 LblDelRow.Visible = true;
            }
            if (MBDGrid.ColSel == 6 || MBDGrid.ColSel == 5)
            {
                TotAmtSpare();
            }
            

        }

        private void MBDGrid_Leave(object sender, EventArgs e)
        {
            try
            {                
                if (MBDGrid.ColSel==1)
                {
                    LblHelp1.Visible = false;
                }                                
                if (MBDGrid.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }               
                else
                {
                    LblDelRow.Visible = false;
                }
                if (MBDGrid.ColSel == 5)
                {
                    TotAmtSpare();
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMacBreak_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdMacBreak.Row;
                if (GrdMacBreak.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdMacBreak.ColSel == 8)
                        {
                            //FrmCustomer_Activated("", e);
                            SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
                            StrAction = "Update";
                            string sp = (Convert.ToString(GrdMacBreak[selectedRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            txtEntryNo.Text = sps[0].Substring(sps[0].Length - 6, 6);
                            txtAccYear.Text = sps[1].ToString();
                            DisplayHeaderTable(Convert.ToString(GrdMacBreak[selectedRow,1]), "SelectHd");
                            DisplayDt(Convert.ToString(GrdMacBreak[selectedRow,1]), "SelectDt");
                            TotAmtSpare();
                            TbCtrlMachineBreak.SelectedTab = Add;
                            TxtLocCode.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdMacBreak.ColSel == 9)
                        {
                            //FrmCustomer_Activated("", e);
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}
                            SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String DMainNo = Convert.ToString(GrdMacBreak[selectedRow, 1]);
                                string TempMainNo = SW.SWGet_Name("EntryNo", "Tbl_MBDMaintainanceHD", "EntryNo", DMainNo);
                                if (DMainNo == TempMainNo)
                                {                                
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.selectMachBreakConf(Convert.ToString(GrdMacBreak[selectedRow,1]),"Delete", "","");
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
                                FillGrid("FillGrid1");
                                MBDGrid.Rows.Count = 1;
                                MBDGrid.Rows.Count = 2;
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                TxtSEntryNo.Clear();
                                TxtLocCode.Focus();
                                txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                FillGrid("FillGrid1");
                                cmbPageSize.SelectedIndex = 1;
                                cmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                                txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaintenanceType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                }
                else
                {
                    Callsearch("Maintenance");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
            }
        }

        private void TxtMaintenanceType_Enter(object sender, EventArgs e)
        {
            label29.Visible = true;
        }

        private void TxtMaintenanceType_Leave(object sender, EventArgs e)
        {
            label29.Visible = false;
        }

        private void TxtMaintenanceType_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyDown = (int)Keys.F1;
            if ((int)e.KeyCode == KeyDown)
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                }
                else
                {
                    Callsearch("Maintenance");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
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
            if (Convert.ToDouble(GrdMacBreak.Rows.Count) > 2)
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
            DataTable dt = new DataTable();
            dt = BL.selectMachBreakConf("", "FillGrid", "", "");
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
                 
                if (TxtSEntryNo.Text != "")
                {
                    GrdMacBreak.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.selectMachBreakConf(TxtSEntryNo.Text, "TextChanged", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdMacBreak.Rows.Add();
                            GrdMacBreak[i + 1, "EntryNo"] = dt.Rows[i]["EntryNo"].ToString();
                            GrdMacBreak[i + 1, "EntryDate"] = Convert.ToDateTime(dt.Rows[i]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                            MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                            GrdMacBreak[i + 1, "MainCode"] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                            GrdMacBreak[i + 1, 3] = dt.Rows[i]["RequisitionNo"].ToString();
                            GrdMacBreak[i + 1, 4] = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_MacBrDownRequestHd", "EntryNo", dt.Rows[i]["RequisitionNo"].ToString())).ToString("dd/MM/yyyy");
                            GrdMacBreak[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                            GrdMacBreak[i + 1, 6] = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdMacBreak);
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaintenanceType_TextChanged(object sender, EventArgs e)
        {            
        }

        private void TxtMaintenanceType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                }
                else
                {
                    Callsearch("Maintenance");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
            }
            e.Handled = true;
        }

        private void txtreqno_KeyDown(object sender, KeyEventArgs e)
        {            
            int KeyDown = (int)Keys.F1;
            if ((int)e.KeyCode == KeyDown)
            {
                if ((TxtLocCode.Text == "") )
                {
                    MessageBox.Show("Location Code  Should Not Be Empty", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else if ((TxtLocCode.Text == "") )
                {
                    MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                //else if ((TxtLocCode.Text != "") && (TxtMaintenanceType.Text == ""))
                //{
                //    MessageBox.Show("Maintenance Category Should Not Be Empty", SW.strCompanyName);
                //    TxtMaintenanceType.Focus();
                //}
                else
                {
                    Callsearch("MainRequest");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.Show(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }            
        }

        private void txtsdt_Validated(object sender, EventArgs e)
        {
            if (txtsdt.Text != "")
            {                
                if (txtsdt.Text.Length < 10)
                {
                    SW.IsDate(txtsdt.Text);
                    txtsdt.Clear();
                    txtsdt.Focus();
                }
                if (StrAction == "Save")
                {
                    if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else if ((!String.IsNullOrEmpty(Convert.ToString(txtreqdate.Text))) && (!String.IsNullOrEmpty(Convert.ToString(txtfdt.Text))))
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(txtsdt.Text)))
                        {
                            DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                            DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text));
                            DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));

                            int result = DateTime.Compare(ReqDate, StartDate);
                            if (result >= 1)
                            {
                                MessageBox.Show("Start Date Should Not Less Than Requisition Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                            int SResult = DateTime.Compare(FinalDate, StartDate);
                            if (SResult < 0)
                            {
                                MessageBox.Show("Start Date Should Not Greater Than Final Date", SW.strCompanyName);
                                txtsdt.Clear();
                                txtsdt.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Start Date", SW.strCompanyName);
                            txtsdt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Requisition No", SW.strCompanyName);
                        txtreqdate.Focus();
                    }
                }
            }            
        }

        private void MBDGrid_AfterEdit(object sender, RowColEventArgs e)
        {
            digit();            
            Stringcheck();
        }

        private void txtst_Leave(object sender, EventArgs e)
        {
            if (txtst.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtst.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtst.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtst.Clear();
                        txtst.Focus();
                    }
                    else
                    {
                        DateTime ReqDate = DateTime.Parse(Convert.ToString(txtreqdate.Text));
                        DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text));
                        int result = DateTime.Compare(ReqDate, StartDate);
                        if (result == 0)
                        {
                            DateTime BDTime = Convert.ToDateTime(txtbdtime.Text);

                            DateTime STime = Convert.ToDateTime(txtst.Text);

                            int TimeResult = DateTime.Compare(BDTime, STime);

                            if (TimeResult >= 1)
                            {
                                MessageBox.Show("StartTime Should Not Less Than BreakDown Time", SW.strCompanyName);
                                txtst.Clear();
                                txtst.Focus();
                            }

                        }
                    }
                }
                                                
            }
        }

        private void txtft_Leave(object sender, EventArgs e)
        {
            // if (txtft.Text == "")
            // {
            //    MessageBox.Show("Final Time should not be empty", SW.strCompanyName);
            //    txtft.Focus();
            // }
            //else 
            if (txtft.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtft.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtft.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtft.Clear();
                        txtft.Focus();
                    }
                    else
                    {
                        if (txtst.Text != "")
                        {
                            if (((txtst.Text != "") && (txtsdt.Text != "")) && ((txtfdt.Text != "") && (txtft.Text != "")))
                            {
                                DateTime StartDate = DateTime.Parse(Convert.ToString(txtsdt.Text) + " " + Convert.ToString(txtst.Text));
                                DateTime FinalDate = DateTime.Parse(Convert.ToString(txtfdt.Text) + " " + Convert.ToString(txtft.Text));

                                TimeSpan t = FinalDate - StartDate;
                                Double Hours = t.TotalHours;

                                String TotalHours = Convert.ToString(Hours);

                                if (TotalHours.Contains(".") == true)
                                {

                                }
                                else
                                {
                                    TotalHours = TotalHours + ".0";
                                }

                                string[] Hrs;
                                Hrs = TotalHours.Split(".".ToCharArray());

                                Double Mins = 0.00;
                                Mins = (Convert.ToDouble("." + Hrs[1]) * 60);
                                String Minutes="";
                                Double MM = 0.00;
                                if ((Mins < 10) && (Mins>=0))
                                {
                                    Minutes = "0"+Convert.ToString(Mins);
                                    MM = Math.Round(Convert.ToDouble(Minutes));
                                    txtshr.Text = Hrs[0] + ":0" + MM;
                                }
                                else
                                {
                                    txtshr.Text = Hrs[0] + ":" + Math.Round(Mins, 0);
                                }
                                                                                                                              

                                int result = DateTime.Compare(StartDate, FinalDate);
                                if (result == 0)
                                {
                                    DateTime STime = Convert.ToDateTime(txtst.Text);

                                    DateTime FTime = Convert.ToDateTime(txtft.Text);

                                    int TimeResult = DateTime.Compare(STime, FTime);

                                    if (TimeResult >= 0)
                                    {
                                        MessageBox.Show("EndTime Should Not Equal/Less Than StartTime", SW.strCompanyName);
                                        txtft.Clear();
                                        txtft.Focus();
                                    }

                                }
                                TotalDownTime();
                                TotalDownTime1();
                            }

                        }
                    }
                }

            }
        }

        private void txtwhfm_Leave(object sender, EventArgs e)
        {
            //if (txtwhfm.Text == "")
            //{
            //    MessageBox.Show("Waiting Hr(s) For Spares should not be empty", SW.strCompanyName);
            //    txtwhfm.Focus();
            //}
            if (!string.IsNullOrEmpty(txtwhfm.Text)||(txtwhfm.Text!="00:00"))                
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtwhfm.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtwhfm.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtwhfm.Clear();
                        txtwhfm.Focus();
                    }                    
                }

            }
        }
        
        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void txtwhrs_Leave(object sender, EventArgs e)
        {
            //if (txtwhrs.Text == "")
            //{
            //    MessageBox.Show("Waiting Hr(s) For Spares should not be empty", SW.strCompanyName);
            //    txtwhrs.Focus();
            //}
            //else
            if (!string.IsNullOrEmpty(txtwhrs.Text) || (txtwhrs.Text != "00:00"))            
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (txtwhrs.Text.Length > 0)
                {
                    if (!rTime.IsMatch(txtwhrs.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtwhrs.Clear();
                        txtwhrs.Focus();
                    }
                }

            }
        }

        private void MBDGrid_SetupEditor(object sender, RowColEventArgs e)
        {
            MBDGrid.Cols[3].Editor = this.textBox1;
            MBDGrid.Cols[4].Editor = this.textBox2;
        }

        private void MBDGrid_Click(object sender, EventArgs e)
        {
            
        }

        private void MBDGrid_CellChanged(object sender, RowColEventArgs e)
        {
            if (MBDGrid.Rows.Count > 1)
            {
                TotAmtSpare();
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void txtcoraction_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(txtcoraction, e);
            SW.DotValidate(txtcoraction, e);
            //SW.charValidate(txtcoraction, e);
        }

        private void txtpreventive_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(txtpreventive, e);
            SW.DotValidate(txtpreventive, e);
            //SW.charValidate(txtpreventive, e);
        }

        private void txtcoraction_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtcoraction, 7, 300, "Corrective Action");
        }

        private void txtpreventive_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtpreventive, 7, 300, "Preventive Action");
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Break Down Maintenance");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    MBDGrid.Rows.Count = 1;
                    MBDGrid.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //CodeGen();
                    ClearText();
                    txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //txtwhfm.Text = "00:00";
                    //txtwhrs.Text = "00:00";
                    TxtLocCode.Focus();
                    String UserCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    txtprepareby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", UserCode);
                    txtPreparedCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMacBreak_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdMacBreak);
            GrdMacBreak.Select(1, 1);
        }

        private void txtnof_TextChanged(object sender, EventArgs e)
        {
                                                                                                                                                                                                                                                                                                                                                              
        }

        private void txtprepareby_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PreName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkMain");
            FrmV.Show(this);
        }

        private void txtprepareby_Leave(object sender, EventArgs e)
        {
            label35.Visible = false;
        }

        private void txtprepareby_Enter(object sender, EventArgs e)
        {
            label35.Visible = true;
        }

        private void TxtSampleQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(TxtSampleQty.Text,e);
        }

        private void txtprepareby_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtServiceMins_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Maintainencefiles";
                    //string targetPath = sourcePath;
                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Maintainencefiles\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last() && (sourceFile != destFile))
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtreqno.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                    if (TxtCert1.Text != "")
                    {
                        String Path1 = Convert.ToString(TxtCert1.Text);
                        string item = Convert.ToString(txtreqno.Text + "-1");
                        FileCopy(Path1, item);
                        TxtCert1.Text = Convert.ToString(UplodeFile);
                    }
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtreqno.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert2.Text));
                    if (TxtCert2.Text != "")
                    {
                        String Path1 = Convert.ToString(TxtCert2.Text);
                        string item = Convert.ToString(txtreqno.Text + "-2");
                        FileCopy(Path1, item);
                        TxtCert2.Text = Convert.ToString(UplodeFile);
                    }
                }
            }

        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtreqno.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert3.Text));
                    if (TxtCert3.Text != "")
                    {
                        String Path1 = Convert.ToString(TxtCert3.Text);
                        string item = Convert.ToString(txtreqno.Text + "-3");
                        FileCopy(Path1, item);
                        TxtCert3.Text = Convert.ToString(UplodeFile);
                    }
                }
            }
        }

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtreqno.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert4.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert4.Text));
                    if (TxtCert4.Text != "")
                    {
                        String Path1 = Convert.ToString(TxtCert4.Text);
                        string item = Convert.ToString(txtreqno.Text + "-4");
                        FileCopy(Path1, item);
                        TxtCert4.Text = Convert.ToString(UplodeFile);
                    }
                }
            }
        }

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtreqno.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert5.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert5.Text));
                    if (TxtCert5.Text != "")
                    {
                        String Path1 = Convert.ToString(TxtCert5.Text);
                        string item = Convert.ToString(txtreqno.Text + "-5");
                        FileCopy(Path1, item);
                        TxtCert5.Text = Convert.ToString(UplodeFile);
                    }
                }
            }

        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtCert1.Text) != "")
            {
                System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtCert2.Text) != "")
            {
                System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtCert3.Text) != "")
            {
                System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
            }
        }

        private void BtnPreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtCert4.Text) != "")
            {
                System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
            }
        }

        private void BtnPreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtCert5.Text) != "")
            {
                System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
            }
        }

        private void BtnUpCancel_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = false;
        }

        private void BtnAttachment_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
        }
                
    }
}
 