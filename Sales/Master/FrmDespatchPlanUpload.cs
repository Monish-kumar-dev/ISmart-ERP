using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using System.Net;
using System.Net.Mail;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmDespatchPlanUpload : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtInsert = new DataTable();
        DataSet dt=new DataSet();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataRow DRow1;
        int IncNo;
        String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        String StrAction, ErrorResult;
        Double FIStk = 0.00;
        Double WIPStk = 0.00;
        Double SCStk = 0.00;

        DataTable planDT;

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

        public FrmDespatchPlanUpload()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int currenrow = GrdPlan.Row;
            GrdPlan[currenrow, 11] = Color.Blue;
        }

        private void FrmDespatchPlan_Load(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.SWRowHeaderNocomp(GrdType);
                SW.SWRowHeaderNocomp(GrdPlan);
                SW.SWGridColor(GrdPack);
                SW.SWRowHeaderNo(GrdPack);
                SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCustCode.Focus();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
               // WaterMark();
                CodeGen();
                new FormBorderizer(this.Controls);

                DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DocumentNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Department", typeof(string)));
                DtData1.Columns.Add(new DataColumn("FilePath", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                FillGrid("FillGrid1");

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid(string Event)
        {
            // GrdType.Rows.Count = 1;

            if (Event == "FillGrid")
            {
                dt = BL.selectDespatchPlanUpload("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            }

            if (Event == "Get")
            {
                dt = BL.selectDespatchPlanUpload(TxtSPlan.Text, "Get", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "");

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.selectDespatchPlanUpload(TxtSPlan.Text, "FillGrid1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }

            FillData(dt, Event);
        }
        private void FillData(DataSet dt, String Event)
        {
            try
            {
                //GrdType.Rows.Count = 1;
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = dt.Tables[0];
                    SW.SWRowHeaderNocomp(GrdType);
                }
                else
                {
                    GrdType.DataSource = dt;
                    GrdType.Refresh();
                }


                /*  for (int i = 0; i < row; i++)
                  {
                      GrdType.Rows.Add();
                      if (Event == "FillGrid1")
                      {
                          GrdType[i + 1, 0] = dt.Tables[0].Rows[i]["RowNumber"].ToString();
                      }
                     GrdType[i + 1, 1] = dt.Tables[0].Rows[i]["PlanNo"].ToString();
                     GrdType[i + 1, 2] = Convert.ToDateTime(dt.Tables[0].Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                     GrdType[i + 1, 3] = dt.Tables[0].Rows[i]["CustomerCode"].ToString();
                     GrdType[i + 1, 4] = dt.Tables[0].Rows[i]["CustomerName"].ToString();
                 *  if (Event != "FillGrid1")
              {
                     
              }
                  }*/



            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmDespatchPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDespatchPlan_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_DespatchPlanUploadHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAcc.Text;            
            if (StrAction == "Update")
            {
                com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAcc.Text;
            }

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanQuantity", typeof(String)));     
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                //if (Convert.ToDouble(GrdPlan[i + 1, 11]) > 0)
                //{
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["PlanNo"] = TxtPlanNo.Text;
                    DRow["ScheduleNo"] = Convert.ToString(GrdPlan[i + 1, 1]);
                    DRow["ScheduleDate"] = Convert.ToString(GrdPlan[i + 1, 2]);
                    DRow["WoNo"] = Convert.ToString(GrdPlan[i + 1, 3]);
                    DRow["Wodate"] = Convert.ToString(GrdPlan[i + 1, 4]);
                    DRow["PartNo"] = Convert.ToString(GrdPlan[i + 1, 5]);
                    DRow["PartName"] = Convert.ToString(GrdPlan[i + 1, 6]);
                    DRow["PlanQuantity"] = Convert.ToString(GrdPlan[i + 1, 8]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                //}
            }
            DtAllocate1 = DtData1;

            DtInsert = BL.DespatchPlanUpload(com.ToString(), TxtEntryDt.Text, TxtPlanNo.Text, TxtPlanDate.Text, Convert.ToString(IncNo), TxtAcc.Text, TxtCustCode.Text, TxtCustName.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            Type, DtAllocate, DtAllocate1, TxtLocationCode.Text);
            DataTable Dt = new DataTable();
            DataTable Dtmail = new DataTable();
             Dt = BL.MailProcesshd("GmailForDespatch", Dtmail, "", "", "", "", TxtCustCode.Text, TxtPlanNo.Text, "");
             if (Dt.Rows.Count > 0)
             {
                 LoadMailReport();
             }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                DtData.Rows.Clear();
                FlexDwgExcel.Rows.Count = 1;
                GrdPlan.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
              //  FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                GrdPlan.Rows.Count = 2;
                TxtCustCode.Focus();
                int currenrow = GrdPlan.Row;
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void LoadMailReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                //String com1 = TxtInvNo.Text;
                //RptOut = new ReportDocument();
                //string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                //String reportPath = String.Format("{0}" + "Reports\\InvoiceNew.rpt", PathNew);
                //RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "2020-2021" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                //Tables tables = RptOut.Database.Tables;
                //foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                //{
                //    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                //    tableLogonInfo.ConnectionInfo = connectionInfo;
                //    table.ApplyLogOnInfo(tableLogonInfo);
                //}
                //RptOut.Refresh();
                //RptOut.RecordSelectionFormula = ("({Tbl_InvoiceHd1.InvoiceNo} = '") + com1 + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                //dt = BL.POSupplierMail("GetEmailID", TxtEntryNo.Text, EmployeeCode);
                //if (dt.Rows.Count > 0)
                //{
                //    FromEmail = dt.Rows[0]["Email1"].ToString();
                //}
                //else
                //{
                //    MessageBox.Show("Please Update the UserMail information");
                //    return;
                //}
                Dt = BL.MailProcesshd("GmailForDespatch", Dtmail, "", "", "", "", TxtCustCode.Text, TxtPlanNo.Text, "");
                if (Dt.Rows.Count > 0)
                {
                    ToMail = Dt.Rows[0]["EmailId"].ToString();
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Despatch Plan Upload", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    //ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Despatch Plan Upload Pending Details";
                    string Planno = Environment.NewLine + "Despatch Plan :" + " " + TxtPlanNo.Text + "" + Environment.NewLine;
                    string CustomerName = Environment.NewLine + "Customer Name :" + " " + TxtCustName.Text + "" + Environment.NewLine;
                    //string Msg1 = Environment.NewLine + Approveditem;
                    //string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "" + Environment.NewLine + "";

                    string Msg1 = "Dear" + " " + TxtCustName.Text + "";
                    string Msg2 = Environment.NewLine + "You didnt upload the document for despatch plan No :"+ TxtPlanNo.Text +" ";
                  //  string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + MdlAuto.CompanyName + Environment.NewLine + "";
                    mail.Body = Msg1 + Environment.NewLine + Msg2;
                   // mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com1 + ".pdf"));

                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("DespatchPlanUploadCallsearch", "LocationMaster", "Location", "", "", "", "", "", "", "", "", "");
                        break;

                    case "PlanNo":
                        SW.SWComSearch("DespatchPlanUploadCallsearch", "PlanNo", "PlanNo", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "DocumentNo":
                        SW.SWComSearch("DespatchPlanUploadCallsearch", "DocumentNo", "DocumentNo", TxtFPartCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("DespatchPlanUploadCallsearch", "EntryNo", "EntryNo", TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        break;
                    case "CustomerCode":
                        SW.SWComSearch("DespatchPlanUploadCallsearch", "CustomerCode", "CustomerCode", TxtSPlan.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        break;
                }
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

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "EntryNo":
                    TxtSPlan.Text = FrmViewNew.listvar;
                    //TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "CustomerCode":
                    TxtSCustCode.Text = FrmViewNew.listvar;
                    //  TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "PlanNo":
                    TxtPlanNo.Text = FrmViewNew.listvar;
                    TxtPlanDate.Text = FrmViewNew.ListSubVar;
                    TxtCustCode.Text=FrmViewNew.ListSubVar1;
                    TxtCustName.Text = FrmViewNew.ListSubVar1;
                  
                                    GrdPlan.Rows.Count = 1;
                                    DataSet DS = new DataSet();
                                    DataSet DS2 = new DataSet();
                                    DS = BL.selectDespatchPlanUpload(TxtPlanNo.Text, "Fill", TxtLocationCode.Text, TxtCustCode.Text, "","", "", "");

                                    int row2 = DS.Tables[0].Rows.Count;
                                
                                    if (row2 > 0)
                                    {
                                      
                                        for (int i = 0; i < row2; i++)
                                        {
                                            GrdPlan.Rows.Add();
                                            GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["ScheduleNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 2] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["WoDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 4] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                                            }
                                         
                                            GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                                            GrdPlan[i + 1, 6] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                            GrdPlan[i + 1, 7] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();

                                            GrdPlan[i + 1, 8] = DS.Tables[0].Rows[i]["PlanQuantity"].ToString();
                                          
                                            }   /*   */

                                        }
                                        SW.SWRowHeaderNoComp(GrdPlan);
                                    
                    
                   break;
                case "DocumentNo":
                  int RowCount1 = FlexDwgExcel.Rows.Count;
                   if ((FlexDwgExcel.Row + 1) == RowCount1)
                   {

                       if (SW.SWFlexGridCheckReapted(FlexDwgExcel, FrmViewNew.listvar, 1))
                       {
                           RowCount1 = FlexDwgExcel.Rows.Count;
                           FlexDwgExcel[RowCount1 - 1, 1] = FrmViewNew.listvar;
                           FlexDwgExcel[RowCount1 - 1, 2] = FrmViewNew.ListSubVar1;
                       }
                       else
                       {
                           MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                       }
                       SW.SWRowHeaderNocomp(FlexDwgExcel);
                   }
                   else
                   {
                       int selectRow1 = FlexDwgExcel.Row;
                       if (SW.SWFlexGridCheckReapted(FlexDwgExcel, FrmViewNew.listvar, 1))
                       {
                           FlexDwgExcel[selectRow1, 1] = FrmViewNew.listvar;
                           FlexDwgExcel[selectRow1, 2] = FrmViewNew.ListSubVar1;
                       }
                       else
                       {
                           MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                       }
                       SW.SWRowHeaderNocomp(FlexDwgExcel);
                   }
                   break;
            }
        }

        

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SWCntrlsClear(this);
                    GrdPlan.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 1;
                    SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    GrdPlan.Rows.Count = 2;
                    BtnSubmit.Enabled = true;
                    TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtCustCode.Focus();
                    int currenrow = GrdPlan.Row;
                    //GrdPlan[currenrow, 11] = Color.Blue;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDespatchPlan_Activated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PlanNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PlanNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtPlanNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PlanNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdPlan_Click(object sender, EventArgs e)
        {
            try
            {
                if (GrdPlan.RowSel >= 1)
                {
                    if (GrdPlan.MouseRow > 0)
                    {

                        if (GrdPlan.ColSel == 11)
                        {
                            int SelectedRow = GrdPlan.Row;
                            TxtFPartCode.Text = TxtCustCode.Text;
                            TxtSplanNo.Text = TxtPlanNo.Text;
                            TxtSwono.Text = Convert.ToString(GrdPlan[SelectedRow, 3]);
                            TxtItemcode.Text = Convert.ToString(GrdPlan[SelectedRow, 5]);
                           
                            //GrpPack.Visible = true;
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                            }
                            if (FlexDwgExcel.Rows.Count == 1)
                            {
                                FlexDwgExcel.Rows.Count = 1;
                                FlexDwgExcel.Rows.Count = 2;
                            }
                            panel1.Visible = true;
                            panel1.BringToFront();
                            FlexDwgExcel.Visible = true;

                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = GrdPlan.Row;
               
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["PlanNo"].ToString() == TxtSplanNo.Text)
                                & (DtData1.Rows[inti]["WoNo"].ToString() == Convert.ToString(GrdPlan[SelectedRow, 3])
                                & (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdPlan[SelectedRow, 5]))
                                & (DtData1.Rows[inti]["CustomerCode"].ToString() == TxtFPartCode.Text)))
                            {
                                FlexDwgExcel.Rows.Count += 1;
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DocumentNo"]);
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["FilePath"]);
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["Department"]);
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

        private void FlexDwgExcel_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if ((FlexDwgExcel.MouseCol > 0) && (FlexDwgExcel.MouseRow > 0))
                {
                    if (FlexDwgExcel.ColSel == 1)
                    {
                        Callsearch("DocumentNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                        FrmV.Show(this);
                    }

                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            
                if ((int)e.KeyCode == keyCode)
                {
                    if (FlexDwgExcel.ColSel == 1)
                    {
                        Callsearch("DocumentNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                        FrmV.ShowDialog(this);
                    }
                    
                }
            
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    SW.SWRowHeaderNocomp(FlexDwgExcel);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexDwgExcel.RowSel;
                int Col = FlexDwgExcel.ColSel;

                FlexDwgExcel.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                SW.SWRowHeaderNocomp(FlexDwgExcel);
            }
            if (e.KeyCode == Keys.Enter)
            {
                
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
        
        }

        private void FlexDwgExcel_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((FlexDwgExcel.MouseCol > 0) && (FlexDwgExcel.MouseRow > 0))
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlexDwgExcel.ColSel == 1)
                    {

                        Callsearch("DocumentNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                        FrmV.Show(this);
                    }
                }
            }
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 3)
            {
                    DialogResult result = openFileDialog1.ShowDialog();
                    if (result == DialogResult.OK)
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        FlexDwgExcel[selectedRow, 5] = file;
                        FileExtension = Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 5]));
                    }
            }
            if (FlexDwgExcel.ColSel == 4)
            {
                    if (Convert.ToString(FlexDwgExcel[selectedRow, 5]) != "")
                    {
                        
                            System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 5]));
                    }
            }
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
                        fileName = fileName.Replace("/", "-");

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DespatchPlanUpload";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DespatchPlanUpload\\" + fileName + "." + sps.Last();
                        string File = Path.GetFileName(ExsitFile);

                        //if (File == fileName + "." + sps.Last())
                        //{
                        //    try
                        //    {
                        //        System.IO.File.Delete(ExsitFile);
                        //    }
                        //    catch (IOException iox)
                        //    {
                        //        Console.WriteLine(iox.Message);
                        //    }
                        //}
                        System.IO.File.Copy(sourceFile, destFile, true);
                    }
                
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = FlexDwgExcel.Row;
            //    String com = TxtLocationCode.Text + txtWoNo.Text;
            
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        ////string PartCode = Convert.ToString(FlexDwgExcel[SelectedRow, 1]);


                        if ((DtData1.Rows[j - 1]["PlanNo"].ToString() == TxtSplanNo.Text)
                            & (DtData1.Rows[j - 1]["WoNo"].ToString() == TxtSwono.Text)
                            & (DtData1.Rows[j - 1]["PartCode"].ToString() == TxtItemcode.Text)
                            & (DtData1.Rows[j - 1]["CustomerCode"].ToString() == TxtFPartCode.Text))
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
        private void button2_Click(object sender, EventArgs e)
        {
            String com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAcc.Text;  

            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 5]);
                string item = Convert.ToString(TxtFPartCode.Text + TxtItemcode.Text + TxtSplanNo.Text + Convert.ToString(FlexDwgExcel[i, 1]));
                FileCopy(Path, item);
                FlexDwgExcel[i, 5] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = FlexDwgExcel.Row;
            InnerDataDel(DtData1);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRowUpload = DtData1.NewRow();
                DRowUpload["EntryNo"] = com.ToString();
                DRowUpload["PlanNo"] = TxtSplanNo.Text;
                DRowUpload["CustomerCode"] = TxtFPartCode.Text;
                DRowUpload["WoNo"] = TxtSwono.Text;
                DRowUpload["PartCode"] = TxtItemcode.Text;
                DRowUpload["DocumentNo"] = Convert.ToString(FlexDwgExcel[i, 1]);
                DRowUpload["Department"] = Convert.ToString(FlexDwgExcel[i, 2]);
                DRowUpload["FilePath"] = Convert.ToString(FlexDwgExcel[i, 5]);
                DRowUpload["SINo"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRowUpload);
                DtAllocate1 = DtData1;
            }
          
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            panel1.Visible = false;
        }

        private void btncncl_Click(object sender, EventArgs e)
        {
            FlexDwgExcel.Rows.Count = 1;
            FlexDwgExcel.Rows.Count = 2;
            panel1.Visible = false;
            panel1.SendToBack();
            FlexDwgExcel.Visible = false;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                   
                }

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlDespatchPlan_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlDespatchPlan.SelectedTab.Text == "Edit")
                {
                    if (GrdType.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        GrdPlan.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                        //CmbPageSize.SelectedIndex = 0;
                        //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        ////TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdPlan.Rows.Count = 2;
                        int currenrow = GrdPlan.Row;
                        GrdPlan[currenrow, 11] = Color.Blue;
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        //CmbPageSize.SelectedIndex = 0;
                        //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        int currenrow = GrdPlan.Row;
                        GrdPlan[currenrow, 11] = Color.Blue;
                        CodeGen();
                    }
                }

                else
                {
                    int currenrow = GrdPlan.Row;
                    GrdPlan[currenrow, 11] = Color.Blue;
                    //TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdPlan.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdPlan.Rows.Count = 2;
                        TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustCode.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String PlanNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectDespatchPlanUpload(PlanNo, "SelectHd", "", "", "", "", "", "");
            if (DS.Tables[0].Rows.Count > 0)
            {

                TxtPlanNo.Text = DS.Tables[0].Rows[0]["PlanNo"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["PlanDate"]) == "")
                {
                    TxtPlanDate.Text = "";
                }
                else
                {
                    TxtPlanDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["PlanDate"]).ToString("dd/MM/yyyy"));
                }
                TxtAcc.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
               
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                
            }
        }

        public void DisplayDtTable(String PlanNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectDespatchPlanUpload(PlanNo, "SelectDt", "", "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            GrdPlan.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdPlan.Rows.Add();
                    GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["ScheduleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["ScheduleDate"]) == "")
                    {
                        GrdPlan[i + 1, 2] = "";
                    }   
                    else
                    {
                        GrdPlan[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["WoDate"]) == "")
                    {
                        GrdPlan[i + 1, 4] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    }
                  
                    string Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                    if (Item == "")
                    {
                        Item = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    }

                    GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPlan[i + 1, 6] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Item);
                    GrdPlan[i + 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Item);
              
                    GrdPlan[i + 1, 8] = DS.Tables[0].Rows[i]["PlanQuantity"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GrdPlan);
            }
        }

        public void DisplayPack(String DCNo, String Type)
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAcc.Text;
                DtData1 = BL.DeleteDespatchPlanUpload(com, "SelectUpload", "", "", "", "", "", "");
                FillInnerGrid(DtData1, "DtData1");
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
                        if (Convert.ToString(GrdType[selectedRow, 1]) != "")
                        {
                            if (GrdType.ColSel == 5)
                            {
                                // FrmDespatchPlan_Activated("", e);
                                SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                                String SLocCode = SW.SWGet_Name("LocCode", "Tbl_DespatchPlanUploadHd", "EntryNo", sp);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                                TxtAcc.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectDesp");
                                TbCtrlDespatchPlan.SelectedTab = Add;
                                TxtCustCode.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (GrdType.ColSel == 6)
                            {
                                SW.SetFunctionalrights("Marketing", "Despatch Plan Upload");
                                // FrmDespatchPlan_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                //string PlanNo = Convert.ToString(GrdType[selectedRow, 1]);
                                //string TblPlanNo = SW.SWGet_Name("PlanNo", "Tbl_DespatchPlanUploadHd", "EntryNo", PlanNo);
                                //if (PlanNo == TblPlanNo)
                                //{
                                //    if (SW.ChkReverseData("This Plan No", "Tbl_InvoiceDt1", "PlanNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "Invoice"))
                                //    {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.DeleteDespatchPlanUpload(Convert.ToString(GrdType[selectedRow, 1]), "Delete", "", "", "", "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            DtData1.Rows.Clear();
                                            //GrdType.Rows.Count = 1;
                                            //GrdType.Rows.Count = 2;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FillGrid("FillGrid1");
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                            TxtCustCode.Focus();
                                    //    }
                                    //}
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    DtData1.Rows.Clear();
                                    //GrdType.Rows.Count = 1;
                                    //GrdType.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid("FillGrid1");
                                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                    TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    TxtCustCode.Focus();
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

        private void TxtSPlan_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EntryNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
            FrmV.ShowDialog(this);
        }

        private void TxtSPlan_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CustomerCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlanUpload");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            Emp1();
        }
        private void Emp()
        {
            if (TxtSPlan.Text == "Press F1 For Choose")
            {
                TxtSPlan.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
        }
        private void Emp1()
        {
            if (TxtSCustCode.Text == "")
            {
                TxtSCustCode.ForeColor = Color.Gray;
                TxtSCustCode.Text = "Press F1 For Choose";
                //this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
                //this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
            }
            if (TxtSPlan.Text == "")
            {
                TxtSPlan.ForeColor = Color.Gray;
                TxtSPlan.Text = "Press F1 For Choose";
                //this.TxtSPlan.Leave += new System.EventHandler(this.TxtSPlan_Leave);
                //this.TxtSPlan.Enter += new System.EventHandler(this.TxtSPlan_Enter);

            }

        }
    }  
}
