using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Security.Cryptography;
using C1.Win.C1FlexGrid;
//using C1.Win.FlagFiles;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using Microsoft.VisualBasic;
//using Newtonsoft.Json.Linq;

namespace SWOT_MFG
{
    public partial class frmAutoEWB : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        BarcodeGenerator BG = new BarcodeGenerator();
        string lsGURL = string.Empty;
        string lsFromSec = string.Empty;
        string strProcess = string.Empty;
        Label lblPortCode = new Label();
        Label lblTransPortCode = new Label();
        string type = string.Empty;
        int portno = 0;
        string lsDistance = "";
        Byte[] Barcode;
        Byte[] Barcode2;
        Byte[] Barcode3;


        public frmAutoEWB()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void frmAutoEWB_Load(object sender, EventArgs e)
        {
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocationName);
          
            pnlTransporter.Visible = false;
            pnlCancel.Visible = false;
            cmbTransportMode.SelectedIndex = 0;
         
           //lpLoadInvoices();
        }
        

        public void Callsearch(string _strOpt)
        {
            try
            {
                string Status, Part;
                switch (_strOpt)
                {
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE B.Inactivate='0' and A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Invoice":

                        if (TxtLocCode.Text != "")
                        {
                            string string4 = "select distinct  A.InvoiceNo,A.InvoiceDate from Tbl_InvoiceHd1 A join Tbl_InvoiceWebAPIErrorLog B on A.InvoiceNo=B.InvoiceNo  where LocationCode='" + TxtLocCode.Text.ToString() + "' and  accyear ='" + MdlAuto.StrAccYear + "' ";

                            SW.SWComSearch(string4, "Invoice", "A.InvoiceNo", "A.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        //SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate, a.InvoiceType from Tbl_InvoiceHd a, Tbl_invoiceDt b where a.invoiceno =b.invoiceno and a.LocationCode = '" + TxtLocCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Transporter":
                        SW.SWComSearch("SELECT PartyCode,PartyName, ISNULL(GSTINNo, '') GSTINNo FROM Tbl_VendorHd WHERE Transporter = 1 ", "Transporter", "PartyCode", "PartyName", this, "Where", "Transporter Code", "Transporter Name", "asc", "GSTINNo", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CountryCode":
                        SW.SWComSearch("select  ExpectedInput,CountryName from tbl_countrycode", "CountryCode", "ExpectedInput", "CountryName", this, "", "Country Code", "Country Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PortCode":
                        SW.SWComSearch("select  InputName,Portname from ViwPortname", "PortCode", "InputName", "Portname", this, "", "Port Code", "Port Name", "Asc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {                   
                    case "Location":
                        grdPrint.Rows.Clear();
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        FrmView.listvar = string.Empty;
                        FrmView.ListSubVar = string.Empty;
                        FrmView.ListSubVar1 = string.Empty;
                        //lpLoadInvoices();
                        break;


                    case "CountryCode":
                        TxtCountryName.Text = FrmView.ListSubVar;
                        lblCountryCode.Text = FrmView.listvar;

                        break;

                    case "PortCode":

                        TxtPortName.Text = FrmView.ListSubVar;
                        lblPortCode.Text = FrmView.listvar;
                        portno = Convert.ToInt32(SW.SWGetTblFld("SlNo", "ViwPortname", "InputName", FrmView.listvar, "", "", "", "").ToString());
                        TxtPortPincode.Text = SW.SWGetTblFld("PinCode", "ViwPortname", "InputName", FrmView.listvar, "", "", "", "").ToString();
                        break;
                   
                    case "Invoice":
                        grdPrint.Rows.Clear();
                        txtInvoiceNo.Text = FrmView.listvar;
                        //lpLoadInvoices();
                        break;
                    case "Transporter":
                        //grdPrint.Rows.Clear();
                        txtTransporter.Tag = FrmView.listvar;
                        txtTransporter.Text = FrmView.ListSubVar;
                        txtTransporterGST.Text = FrmView.ListSubVar1;
                        lblTransPortCode.Text = FrmView.listvar;
                    
                        //if (FrmView.listvar.Equals("VC1664"))
                        //{
                        //    txtTransporter.Enabled = true;
                        //    txtTransporter.ReadOnly = false;
                        //    txtTransporterGST.Enabled = true;
                        //    txtTransporterGST.ReadOnly = false;
                        //}
                        //else
                        //{
                        //    txtTransporter.ReadOnly = true;
                        //    txtTransporterGST.Enabled = false;
                        //}
                        ////txtra
                        break;
                }
            }
            catch (Exception ex)
            {
                //Do Nothing
            }
        }

        static public byte[] Encryption(byte[] Data, RSAParameters RSAKey, bool DoOAEPPadding)
        {
            try
            {
                byte[] encryptedData;
                using (RSACryptoServiceProvider RSA = new RSACryptoServiceProvider())
                {
                    RSA.ImportParameters(RSAKey);
                    encryptedData = RSA.Encrypt(Data, DoOAEPPadding);
                } return encryptedData;
            }
            catch (CryptographicException e)
            {
                Console.WriteLine(e.Message);
                return null;
            }
        } 

        private void btnShow_Click(object sender, EventArgs e)
        {


            if (Convert.ToDateTime(dtpFromDate.Value.ToString("dd-MMM-yyyy")) > Convert.ToDateTime(dtpToDate.Value.ToString("dd-MMM-yyyy")))
            {
                MessageBox.Show("Invalid date selection", "Auto EWB", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Location Code should not be empty.");
                return;
            }
            if (txtInvoiceNo.Text != "")
            {
                strProcess = "Invoice";
            }
            else
            {
                strProcess = "All";
            }

           
            lpLoadInvoices();

        }

        private void lpLoadInvoices()
        {
            try
            {
              
                this.Cursor = Cursors.WaitCursor;
                grdPrint.Rows.Clear();
                DataTable DT = new DataTable();
                string strEBillNo1=string.Empty;

                DT = BL.InvoiceEwbRefIdReport(txtInvoiceNo.Text.ToString(), TxtLocCode.Text, MdlAuto.StrAccYear, dtpFromDate.Value.ToString("dd-MM-yyyy"), dtpToDate.Value.ToString("dd-MM-yyyy"), strProcess);
                
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        grdPrint.Rows.Add();
                        grdPrint.Rows[i].Cells[0].Value = Convert.ToString(DT.Rows[i]["InvoiceType"]);
                        grdPrint.Rows[i].Cells[1].Value = Convert.ToString(DT.Rows[i]["InvoiceNo"]);
                        grdPrint.Rows[i].Cells[2].Value = Convert.ToDateTime(DT.Rows[i]["InvoiceDate"]).ToString("ddMMyyyy");
                        grdPrint.Rows[i].Cells[3].Value = Convert.ToString(DT.Rows[i]["CustomerName"]);
                        grdPrint.Rows[i].Cells[4].Value = Convert.ToString(DT.Rows[i]["Irn"]);
                        grdPrint.Rows[i].Cells[5].Value = Convert.ToString(DT.Rows[i]["ewbNo"]);
                        grdPrint.Rows[i].Cells[6].Value = Convert.ToString(DT.Rows[i]["eRefId"]);
                        grdPrint.Rows[i].Cells[7].Value = Convert.ToString(DT.Rows[i]["ewbDate"]);
                        grdPrint.Rows[i].Cells[8].Value = Convert.ToString(DT.Rows[i]["eValidupToDate"]);
                        grdPrint.Rows[i].Cells[9].Value = Convert.ToString(DT.Rows[i]["ErrorCode"]);
                        grdPrint.Rows[i].Cells[10].Value = Convert.ToString(DT.Rows[i]["ErrorDesc"]);
                        grdPrint.Rows[i].Cells[11].Value = Convert.ToString(DT.Rows[i]["errorSource"]);

                        grdPrint.Rows[i].Cells[18].Value = Convert.ToString(DT.Rows[i]["CustomerCode"]);

                        //grdPrint.Rows[i].Cells[18].Value = Convert.ToString(DT.Rows[i]["PartCode"]);
                        //grdPrint.Rows[i].Cells[19].Value = Convert.ToString(DT.Rows[i]["TotalAmount"]);
                        //grdPrint.Rows[i].Cells[20].Value = Convert.ToString(DT.Rows[i]["TaxAmt"]);
                        //grdPrint.Rows[i].Cells[21].Value = Convert.ToString(DT.Rows[i]["SerTaxAmt"]);
                        //grdPrint.Rows[i].Cells[22].Value = Convert.ToString(DT.Rows[i]["TcsAmount"]);
                        //grdPrint.Rows[i].Cells[23].Value = Convert.ToString(DT.Rows[i]["Rate"]);
                        //grdPrint.Rows[i].Cells[24].Value = Convert.ToString(DT.Rows[i]["Amount"]);
                        //grdPrint.Rows[i].Cells[25].Value = Convert.ToString(DT.Rows[i]["EDAmt"]);
                        //grdPrint.Rows[i].Cells[26].Value = Convert.ToString(DT.Rows[i]["Qty"]);
                        //grdPrint.Rows[i].Cells[27].Value = Convert.ToString(DT.Rows[i]["CustomerPoNo"]);
                        //grdPrint.Rows[i].Cells[28].Value = Convert.ToString(DT.Rows[i]["IncNo"]);
                        //grdPrint.Rows[i].Cells[29].Value = Convert.ToString(DT.Rows[i]["AccInvoiceNo"]);
                    }
                }
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void grdPrint_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            string strInsert = string.Empty;
            string strInvoice = string.Empty;
            string strEBillFlag = string.Empty;
            string strEBillNo = string.Empty;
            string strIrnNo = string.Empty;
            string strError3 = string.Empty;
            string strAckNo = string.Empty;
            DataTable dtt = new DataTable();

            string PrintDetails = string.Empty;

            string lsAction = "Generate";

            if (grdPrint.CurrentCell.ColumnIndex == 12)
            {

                string lsInvoiceType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                string lsInvoiceDate = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[2].Value);
                string lsEWBNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                string lsIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                string lsErrCode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[9].Value);
                string lsErrDesc = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[10].Value);
                string lsErrSource = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[11].Value);


                if (lsIrnNo == "")
                {

                    //string strUpdate = SW.SWGet_Name("Flag", "Tbl_InvoiceWebAPIHd1");


                    if (lsAction == "Generate")
                    {

                        strEBillFlag = SW.SWGet_Name("Flag", "Tbl_InvoiceWebAPIHd1", "InvoiceNo", lsInvoiceNo.ToString());


                        if (strEBillFlag == "Error")
                        {
                            MessageBox.Show("Error :" + " " + lsErrCode + " : " + lsErrDesc.ToString());
                            return;
                        }
                        else if (strEBillFlag == "ErrUpdate")
                        {

                            strIrnNo = SW.SWGet_Name("Irn", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                            if (strIrnNo != "")
                            {
                                MessageBox.Show("Already IrnNo generated.");
                                return;
                            }
                            else
                            {

                            }
                        }
                        else if (strEBillFlag == "Insert")
                        {
                            MessageBox.Show("Irn No is not generated do you want to generate click GenInvIrn button.");
                            return;

                        }

                        //FileInfo config_file = new FileInfo(String.Format("{0}\\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace(@"CymtecWebAPI\bin\Release", "")));

                        // System.Diagnostics.Process.Start(@"D:/Kohi_Akka_FinalSource/IsmartCymtec_WebApi/IsmartCymtecWebApi/IsmartCymtecWebApi/bin/Debug/IsmartCymtecWebApi.exe", null, null, null);
                        //System.pr "C:\Users\kohila\Desktop\Prema_17-10-2020\WEbAPIConsoleTest\Test\Test\bin\Debug\Test.exe";
                    }

                }
                else
                {

                    if (lsIrnNo != "")
                    {
                        strEBillNo = SW.SWGet_Name("ewbNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                        if (strEBillNo == "")
                        {
                            MessageBox.Show("EwayBill is not generated.Want to generate EwayBill click GenEwbno button.");
                            return;
                        }
                        else if (strEBillNo != "" && lsErrCode == "")
                        {
                            MessageBox.Show("EwayBill generated.Want to Update the details click GenEwbno button.");
                            return;
                        }
                        else if (strEBillNo != "" && lsErrCode != "")
                        {

                            MessageBox.Show("Error :" + " " + lsErrCode + " : " + lsErrDesc.ToString());
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("IrnNo not generated.Click GenInvIrn Button want to generate IrnNo.");
                        return;
                    }


                }
            }
            if (grdPrint.CurrentCell.ColumnIndex == 13)
            {

                string lsInvoiceType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                string lsInvoiceIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);

                //strEBillNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                //lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);

                //strIrnNo = SW.SWGet_Name("Irn", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                //strEBillNo = SW.SWGet_Name("ewbNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                //strAckNo = SW.SWGet_Name("AckNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                if (lsInvoiceIrnNo == "")
                {
                    lsAction = "Generate";

                    lsFromSec = "GenInvoiceIRNno";


                    if (MessageBox.Show("Do you want to " + lsAction + " IrnNo?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    {

                        if (lsInvoiceNo.Equals(string.Empty))
                        {
                            MessageBox.Show("Invoice No. is empty", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }

                        if (lsInvoiceType == "DBN")
                        {
                            strInsert = "GenDebitNoteIRN";
                        }
                        else if (lsInvoiceType == "CRN")
                        {
                            strInsert = "GenCreditNoteIRN";
                        }
                        else
                        {
                            strInsert = "GenInvoiceIRN";
                        }
                        FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                        string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblIrnnum.Text.ToString() + "\"";

                        //string str = '"' + strInsert + '"' + " " + '"' + lsInvoiceNo + '"';

                        System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);

                        if (txtInvoiceNo.Text != "")
                        {
                            strProcess = "Invoice";
                        }
                        else
                        {
                            strProcess = "All";
                        }


                        lpLoadInvoices();


                        //label11.Visible = false;
                        //label12.Visible = false;
                        //cmbReasonCode.Visible = false;
                        //txtReasonRemarks.Visible = false;


                        //pnlTransporter.BringToFront();
                        //pnlTransporter.Visible = true;
                        //pnlCancel.Visible = false;
                    }
                    else
                    {
                        pnlTransporter.Visible = false;
                    }

                }
                else if (lsInvoiceIrnNo != "")
                {
                    MessageBox.Show("Already IrnNo generated.");
                    return;
                }

                else
                {
                    string lsErrCode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[9].Value);
                    string lsErrDesc = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[10].Value);

                    if (lsErrDesc != "")
                    {
                        MessageBox.Show("Error :" + " " + lsErrDesc.ToString());
                        return;
                    }

                }
            }


            if (grdPrint.CurrentCell.ColumnIndex == 14)
            {
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);


                string lsInvoiceIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);

                string lsEWBNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);


                string invNo = SW.SWGet_Name("InvoiceNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                string expNo = SW.SWGet_Name("exportinvoiceno", "tbl_exportinvhd", "exportinvoiceno", lsInvoiceNo.ToString());

                string saleNo = SW.SWGet_Name("SalesReturnNo", "tbl_salesreturnhd", "SalesReturnNo", lsInvoiceNo.ToString());

                if (saleNo != "")
                {
                    if (lsInvoiceIrnNo.ToString() != "")
                    {
                        MessageBox.Show("EwayBillNo could not generate for Sales return.");
                        return;
                    }

                }

               
                if (invNo.ToString() != "")
                {
                    strEBillNo = SW.SWGet_Name("ewbNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());
                    type = "Invoice";
                }
                else if (expNo.ToString() != "")
                {
                    strEBillNo = SW.SWGet_Name("ewbNo", "tbl_exportinvhd", "exportinvoiceno", lsInvoiceNo.ToString());
                    type = "Export";
                }
              


                if (lsInvoiceIrnNo.ToString() != "")
                {

                    if (strEBillNo == "")
                    {
                        lsAction = "Generate the EwBillNo";

                        lsFromSec = "UpdateInvIRN";

                        if (MessageBox.Show("Do you want to " + lsAction + " ?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                        {
                            if (lsInvoiceNo.Equals(string.Empty))
                            {
                                MessageBox.Show("Invoice No. is empty", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                return;
                            }

                            if (invNo.ToString() != "")
                            {

                                label11.Visible = false;
                                label12.Visible = false;
                                cmbReasonCode.Visible = false;
                                txtReasonRemarks.Visible = false;


                                pnlTransporter.BringToFront();
                                pnlTransporter.Visible = true;
                                pnlCancel.Visible = false;
                                groupBox2.Visible = false;

                            }
                            if (expNo.ToString() != "")
                            {

                                label11.Visible = false;
                                label12.Visible = false;
                                cmbReasonCode.Visible = false;
                                txtReasonRemarks.Visible = false;


                                pnlTransporter.BringToFront();
                                pnlTransporter.Visible = true;
                                pnlCancel.Visible = false;
                                groupBox2.Visible = true;
                            }
                            txtVehicleNo.Text = "TN21AV5460";

                        }
                        else
                        {
                            pnlTransporter.Visible = false;
                        }

                    }
                    else
                    {
                        lsAction = "Update  the Transport";

                        lsFromSec = "UpdateInvIRN";

                        if (MessageBox.Show("EwBillNo is generated.Do you want to " + lsAction + " Details?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                        {
                            if (invNo.ToString() != "")
                            {

                                label11.Visible = false;
                                label12.Visible = false;
                                cmbReasonCode.Visible = false;
                                txtReasonRemarks.Visible = false;


                                pnlTransporter.BringToFront();
                                pnlTransporter.Visible = true;
                                pnlCancel.Visible = false;
                                groupBox2.Visible = false;
                            }
                            if (expNo.ToString() != "")
                            {

                                label11.Visible = false;
                                label12.Visible = false;
                                cmbReasonCode.Visible = false;
                                txtReasonRemarks.Visible = false;


                                pnlTransporter.BringToFront();
                                pnlTransporter.Visible = true;
                                pnlCancel.Visible = false;
                                groupBox2.Visible = true;
                            }
                            txtVehicleNo.Text = "TN21AV5460";

                        }
                        else
                        {
                            pnlTransporter.Visible = false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("IrnNo is not Generated");
                    return;
                }


            }
            if (grdPrint.CurrentCell.ColumnIndex == 15)
            {

                lsFromSec = "CanIrnEWB";

                lsAction = "Cancel";

                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);


                string lsInvoiceIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);

                string lsEWBNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);



                string saleNo = SW.SWGet_Name("SalesReturnNo", "tbl_salesreturnhd", "SalesReturnNo", lsInvoiceNo.ToString());

                if (saleNo != "")
                {
                    if (lsInvoiceIrnNo.ToString() != "")
                    {
                        MessageBox.Show("EwayBillNo could not generate for Sales return.");
                        return;
                    }

                }
                
                
                
                
                if (lsInvoiceIrnNo.ToString() != "")
                {
                    if (lsEWBNo.ToString() != "")
                    {
                        if (MessageBox.Show("Do you want to " + lsAction + " this EwayBillNo?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                        {

                            pnlTransporter.Visible = false;
                            pnlCancel.Visible = true;
                            pnlCancel.BringToFront();
                        }
                        else
                        {
                            pnlCancel.Visible = false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("IrnNo is not Generated");
                    return;
                }
              
            }
            if (grdPrint.CurrentCell.ColumnIndex == 16)
            {
                lsFromSec = "CanInvIrnNo";

                lsAction = "Cancel";

                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                string lsIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);


                lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);

                //if (lsIrnNo.ToString() != "")
                //{
                    if (MessageBox.Show("Do you want to " + lsAction + " this invoiceIrnNo?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    {

                        pnlTransporter.Visible = false;
                        pnlCancel.Visible = true;
                        pnlCancel.BringToFront();
                    }
                    else
                    {
                        pnlCancel.Visible = false;
                    }
                //}
               // else
                //{
                    //MessageBox.Show("IrnNo is not Generated");
                    //return;
                //}
            }
            if (grdPrint.CurrentCell.ColumnIndex == 17)
            {

                string Cym_Inv_Format = string.Empty;
                string lsInvoiceType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                string lsIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[4].Value);

                string lsType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);

                string custCode=Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[18].Value);


                string accyr = MdlAuto.StrAccYear;

                strProcess = "Report";

                //  if (lsType == "Manufacturing")
                // {
                // Cym_Inv_Format = "MFG" + TxtInvDt.Text.Substring(8, 2);
                //Cym_Inv_Format = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[29].Value);
                //}

                string NewLine = "\t";
                string strQRcode = "";
                string strQRcode1 = "";
                if (lsInvoiceType == "DBN")
                {
                     strQRcode = SW.SWGet_Name("SignedQRCode", "tbl_DebitNoteht", "DebitNoteNo", lsInvoiceNo.ToString());

                    string strSignInvoice = SW.SWGet_Name("SignedInvoice", "tbl_DebitNoteht", "DebitNoteNo", lsInvoiceNo.ToString());
                }
                else if (lsInvoiceType == "CRN")
                {
                     strQRcode = SW.SWGet_Name("SignedQRCode", "tbl_CreditNoteht", "CreditNoteNo", lsInvoiceNo.ToString());

                    string strSignInvoice = SW.SWGet_Name("SignedInvoice", "tbl_CreditNoteht", "CreditNoteNo", lsInvoiceNo.ToString());
                }
                else
                {
                strQRcode = SW.SWGet_Name("SignedQRCode", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                strQRcode1 = SW.SWGet_Name("SignedQRCode", "tbl_ExportInvHd", "ExportInvoiceNo", lsInvoiceNo.ToString());

                string strSignInvoice = SW.SWGet_Name("SignedInvoice", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());
                }
         

                //if (custCode == "C001" || custCode == "C002")
                //{

                //    dtt = BL.InvoiceEwbRefIdReport(lsInvoiceNo.ToString(), TxtLocCode.Text, MdlAuto.StrAccYear, dtpFromDate.Value.ToString("dd-MMM-yyyy"), dtpToDate.Value.ToString("dd-MMM-yyyy"), strProcess);


                //    if (dtt.Rows.Count > 0)
                //    {

                //        Double qty = Convert.ToDouble(dtt.Rows[0]["Qty"].ToString());
                //        Double Qty1 = Math.Round(Convert.ToDouble(qty), 2);

                //        Cym_Inv_Format = Convert.ToString(dtt.Rows[0]["AccInvoiceNo"]);

                //        PrintDetails = PrintDetails + "TD" + Convert.ToString(dtt.Rows[0]["CustomerPoNo"].ToString()) +
                //            SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "Itemcode", Convert.ToString(dtt.Rows[0]["PartCode"].ToString())) + "\r\n" +//Shopcode+PO+Customer partno //com.ToString()
                //        Cym_Inv_Format + "\t" +//Invoiceno //+ Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[28].Value) 
                //        Convert.ToDateTime(dtt.Rows[0]["InvoiceDate"]).ToString("ddMMyyyy").Replace("/", "") + Qty1 + "\t" +//InvoiceDate+Qty //Convert.ToString(GridInvoice[i + 1, 13]).Substring(0,Convert.ToString(GridInvoice[i + 1, 13]).Length -3)
                //            //Convert.ToString(GridInvoice[i + 1, 34]) + "\t" +//Total Invoice Value
                //       Convert.ToString(Convert.ToDouble(dtt.Rows[0]["TotalAmount"].ToString()) + Convert.ToDouble(dtt.Rows[0]["TcsAmount"].ToString())) + "\t" +//Total Invoice Value
                //        SW.SWGet_Name("TariffNo", "Tbl_Itemhd", "Itemcode", Convert.ToString(dtt.Rows[0]["PartCode"].ToString())) + "0.00" + "\t" +//Tariff 
                //        Convert.ToString(dtt.Rows[0]["TaxAmt"]) + "\t" + //S-GST
                //        Convert.ToString(dtt.Rows[0]["SerTaxAmt"]) + "\t" +  //I-GST [CESS AMOUNT]
                //       Convert.ToString(dtt.Rows[0]["TcsAmount"]) + "\t" +//   CONSIGNEE PART COST [SHEE.CESS AMOUNT]
                //        Convert.ToString(dtt.Rows[0]["Rate"]) + "\t" + //Unit Rate
                //        Convert.ToString(dtt.Rows[0]["Amount"]) + "\t" +//Sub Total
                //         Convert.ToString(dtt.Rows[0]["EDAmt"]) + "\t" + //C-GST
                //        "0.00" + "\t" + //Show Zero 
                //        "0.00" + "\t" + //  ADD.EXCISE DUTY AMOUNT
                //        Convert.ToString(dtt.Rows[0]["Amount"]) + "\t" + //ASSESSABLE VALUE [VAT AMOUNT]
                //        "0.00" + "\t" + // CST AMOUNT
                //        "0.00" + "\t" + //TOOL COST 
                //        "0.00" + "\t" + //CONSIGNEE MATL COST
                //        "33AADCC3033F1ZB" + "\t" + // GSTN*/
                //        "0.00" + "\t" + //RETURNABLE DC no
                //        Convert.ToString(lsIrnNo.ToString()) +  //Irn
                //        NewLine;

                //    }
                //}
                
                if (lsIrnNo != "")
                {

                    SqlConnection con = SW.SwotConnection();

                    try
                    {
                        if (strQRcode != "")
                        {
                            
                              Barcode = BG.Encode(strQRcode, picEncodedBarCode.Height + 200, picEncodedBarCode.Width + 200, "QR", picEncodedBarCode);

                            //Byte[] barcode2 = BG.Encode(strSignInvoice, picEncodedBarCode2.Height + 1400, picEncodedBarCode2.Width + 1400, "QR", picEncodedBarCode2);
                            if (PrintDetails != "")
                            {
                                 Barcode2 = BG.Encode(PrintDetails, picPrintDetails.Height + 200, picPrintDetails.Width + 200, "QR", picPrintDetails);

                            }
                            con.Open();
                            string SQL;
                            if (lsInvoiceType == "DBN")
                            {
                                SQL="Update tbl_DebitNoteht Set SignedQRCodeimg = @Image,Barcode=@Image2 Where DebitNoteNo = '" + lblInvoiceNo.Text.ToString() + "'";
                            }
                            else if (lsInvoiceType == "CRN")
                            {
                                SQL = "Update tbl_CreditNoteht Set SignedQRCodeimg = @Image,Barcode=@Image2 Where CreditNoteNo = '" + lblInvoiceNo.Text.ToString() + "'";
                            }
                            else
                            {
                                SQL = "Update tbl_invoicehd1 Set SignedQRCodeimg = @Image,Barcode=@Image2 Where InvoiceNo = '" + lblInvoiceNo.Text.ToString() + "'";
                        
                            }
                            //cmd1.Parameters.Add("@Image", SqlDbType.Image).Value = Barcode;
                            //cmd1.Parameters.Add("@Image2", SqlDbType.Image).Value = Barcode2;
                            SqlCommand cmd1 = new SqlCommand(SQL, con);
                            cmd1.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode == null ? -1 : Barcode.Length).Value = Barcode ?? (object)DBNull.Value;
                            cmd1.Parameters.Add("@Image2", SqlDbType.VarBinary, Barcode2 == null ? -1 : Barcode2.Length).Value = Barcode2 ?? (object)DBNull.Value;
                            cmd1.ExecuteNonQuery();
                            con.Close();


                            MessageBox.Show("Report Generated");
                            if (lsInvoiceType == "DBN")
                            {
                            }
                            else if (lsInvoiceType == "CRN")
                            {
                            }
                            else
                            {
                                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    string strFormula = "({Tbl_InvoiceHd1.InvoiceNo} = '" + lblInvoiceNo.Text.ToString() + "')";

                                    FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                                    frmrep1.Show();

                                }
                            }
                            return;

                        }

                        if (strQRcode1 != "")
                        {
                            con.Open();

                             Barcode3 = BG.Encode(strQRcode1, picEncodedBarCode.Height + 200, picEncodedBarCode.Width + 200, "QR", picEncodedBarCode);

                            SqlCommand cmd2 = new SqlCommand("Update tbl_ExportInvHd Set SignedQRCodeimg = @Image Where ExportInvoiceNo = '" + lblInvoiceNo.Text.ToString() + "'", con);
                            cmd2.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode3 == null ? -1 : Barcode3.Length).Value = Barcode3 ?? (object)DBNull.Value;
                            //cmd2.Parameters.Add("@Image", SqlDbType.Image).Value = Barcode3;
                            cmd2.ExecuteNonQuery();
                            con.Close();


                            MessageBox.Show("Report Generated");
                            if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string strFormula = "({Tbl_InvoiceHd1.InvoiceNo} = '" + lblInvoiceNo.Text.ToString() + "')";

                                FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                                frmrep1.Show();

                            }
                            return;
                        }

                    }
                    catch (Exception ex)
                    {
                    }
                }

                else
                {
                    MessageBox.Show("IrnNo is not Generated.");
                    return;
                }



                //if (grdPrint.CurrentCell.ColumnIndex == 13)
                //{
                //    lsFromSec = "UpdateEWB";

                //    lsAction = "Update  the Transport";

                //    string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                //    lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                //    string lsEWBNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                //    lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);

                //    strEBillNo = SW.SWGet_Name("ewbNo", "tbl_invoicehd1", "InvoiceNo", lsInvoiceNo.ToString());

                //    if (strEBillNo != "")
                //    {
                //        if (MessageBox.Show("Already eWbNo is generated." + "\n\nDo you want to " + lsAction + " Details?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                //        {
                //            if (lsInvoiceNo.Equals(string.Empty))
                //            {
                //                MessageBox.Show("Invoice No. is empty", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //                return;
                //            }

                //            pnlTransporter.BringToFront();
                //            pnlTransporter.Visible = true;
                //            pnlCancel.Visible = false;

                //        }

                //    }
                //    else
                //    {
                //        string lsErrCode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[9].Value);
                //        string lsErrDesc = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[10].Value);

                //        if (lsErrDesc != "")
                //        {
                //            MessageBox.Show("Error :" + " " + lsErrDesc.ToString());
                //            return;
                //        }

                //    }

                //}

                //if (grdPrint.CurrentCell.ColumnIndex == 14)
                //{

                //    lsFromSec = "CanEWB";

                //    lsAction = "Cancel";



                //    string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                //    lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                //    string lsEWBNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                //    lblEwBNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);

                //    if (MessageBox.Show("Do you want to " + lsAction + " this invoice?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                //    {

                //        pnlTransporter.Visible = false;
                //        pnlCancel.Visible = true;
                //        pnlCancel.BringToFront();
                //    }
                //}

            }

        }

        static public byte[] Decryption(byte[] Data, RSAParameters RSAKey, bool DoOAEPPadding)
        {
            try
            {
                byte[] decryptedData;
                using (RSACryptoServiceProvider RSA = new RSACryptoServiceProvider())
                {
                    RSA.ImportParameters(RSAKey);
                    decryptedData = RSA.Decrypt(Data, DoOAEPPadding);
                }
                return decryptedData;
            }
            catch (CryptographicException e)
            {
                Console.WriteLine(e.ToString());
                return null;
            }
        }
   

        private string lpGerenareEWBOAuth()
        {
            try
            {
                string lsToken = string.Empty;
               
                string json = "{";
                json += "\"username\": \"umashankar.k@mayaappliances.com\",";
                json += "\"password\" : \"Mayaappliances@123\",";
                json += "\"client_id\":\"iyWAzBNstyCoCmidNA\",";
                json += "\"client_secret\":\"BCzqJsNmQtMqlohCzrSZXOzm\",";
                json += "\"grant_type\":\"password\"";
                json += "}";


                //var httpWebRequest = (HttpWebRequest)WebRequest.Create("https://clientbasic.mastersindia.co/oauth/access_token");
                var httpWebRequest = (HttpWebRequest)WebRequest.Create("https://pro.mastersindia.co/oauth/access_token");
                httpWebRequest.ContentType = "application/json";
                httpWebRequest.Method = "POST";
                //httpWebRequest.Headers.Add("X-cleartax-auth-token", "ea7ff35b-4688-4b1b-98dd-ea3c09d56fe2");

                httpWebRequest.ContentLength = json.Length;
                using (Stream requestStream = httpWebRequest.GetRequestStream())
                {
                    byte[] postBuffer = Encoding.ASCII.GetBytes(json);
                    requestStream.Write(postBuffer, 0, postBuffer.Length);
                }
                using (HttpWebResponse response = (HttpWebResponse)httpWebRequest.GetResponse())
                {
                    using (Stream responseStream = response.GetResponseStream())
                    {
                        using (StreamReader responseReader = new StreamReader(responseStream))
                        {
                            string jsonResilt = responseReader.ReadToEnd();

                            //JObject ojObject = JObject.Parse(jsonResilt);
                            //JValue jval = (JValue)ojObject["access_token"];
                            //lsToken = Convert.ToString(jval.Value);
                        }
                    }
                }

                return lsToken;
            }
            catch (WebException ex)
            {
                return "ERROR";
            }
        }


        private string lpGetDistanceEWB(string aToken, string aFromPinCode, string aToPinCode)
        {
            try
            {
                string lsDistance = string.Empty;
                //string json = "{";
                //json += "\"username\": \"testeway@mastersindia.co\",";
                //json += "\"password\" : \"Test@1234\",";
                //json += "\"client_id\":\"fIXefFyxGNfDWOcCWn\",";
                //json += "\"client_secret\":\"QFd6dZvCGqckabKxTapfZgJc\",";
                //json += "\"grant_type\":\"password\"";
                //json += "}";

                string lsStr = "http://pro.mastersindia.co/distance?access_token="+ aToken.Trim() +"&fromPincode="+ aFromPinCode +"&toPincode="+ aToPinCode +"";
                var httpWebRequest = (HttpWebRequest)WebRequest.Create("http://pro.mastersindia.co/distance?access_token=" + aToken + "&fromPincode=" + aFromPinCode + "&toPincode=" + aToPinCode + "");
                httpWebRequest.ContentType = "application/json";
                httpWebRequest.Method = "GET";
                //httpWebRequest.Headers.Add("X-cleartax-auth-token", "ea7ff35b-4688-4b1b-98dd-ea3c09d56fe2");

                //httpWebRequest.ContentLength = json.Length;
                //using (Stream requestStream = httpWebRequest.GetRequestStream())
                //{
                //    byte[] postBuffer = Encoding.ASCII.GetBytes(json);
                //    requestStream.Write(postBuffer, 0, postBuffer.Length);
                //}
                using (HttpWebResponse response = (HttpWebResponse)httpWebRequest.GetResponse())
                {
                    using (Stream responseStream = response.GetResponseStream())
                    {
                        using (StreamReader responseReader = new StreamReader(responseStream))
                        {
                            string jsonResilt = responseReader.ReadToEnd();

                            //JObject ojObject1 = JObject.Parse(jsonResilt);
                            //JObject ojObject = (JObject)ojObject1["results"];
                            //JValue jvalStatus = (JValue)ojObject["status"];
                            //JValue jval = (JValue)ojObject["distance"];
                            lsDistance = "";// Convert.ToString(jval.Value);
                            //if (lsStatus.ToUpper().Equals("GENERATED"))
                            //{

                            //}
                        }
                    }
                }

                return lsDistance;
            }
            catch (Exception ex)
            {
                return "ERROR";
            }
        }

        private void lpGenerateEWBMaster(string aInvoiceType, string aInvoiceNo, string aInvoiceDate)
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;
                string lsInvoiceType = aInvoiceType;
                string lsInvoiceNo = aInvoiceNo;
                string lsInvoiceDate = aInvoiceDate;
                double ldblTotalValue = 0;
                string lsFromPincode = string.Empty;
                string lsToPincode = string.Empty;
                string lsDlvPincode = string.Empty;
                string lsVehicleNo = string.Empty;

                string lsFromGSTNo = string.Empty;
                string lsToGSTNo = string.Empty;
                string lsDeliveryGSTNo = string.Empty;
                string lsTransportGSTNo = string.Empty;
                string lsTransportName = string.Empty;
                string lsTransportCode = string.Empty;

                DataTable DT = new DataTable();
                DataSet DS = new DataSet();
              //  DT = BL.SelectBranchEmailID(TxtLocCode.Text);
                string lsBranchEmailId = "";
                if (DT.Rows.Count > 0)
                {
                    lsBranchEmailId = Convert.ToString(DT.Rows[0][0]);
                }

                DT.Clear();
                //DS = BL.SelectEWBInvoice(lsInvoiceType, lsInvoiceNo);

                lsInvoiceNo = lsInvoiceNo.Replace("/" + MdlAuto.StrAccYear, "");
                lsInvoiceNo = lsInvoiceNo.Replace("-", "");
                lsInvoiceNo = lsInvoiceNo.Replace(".", "");
                if (DS.Tables.Count > 0)
                {

                    string lsOAuthToken = lpGerenareEWBOAuth();

                    DT = DS.Tables[3];
                  
                    string lsToState = Convert.ToString(DT.Rows[0]["ToState"]);
                    string lsCGST = Convert.ToString(DT.Rows[0]["CGST"]);
                    string lsSGST = Convert.ToString(DT.Rows[0]["SGST"]);
                    string lsIGST = Convert.ToString(DT.Rows[0]["IGST"]);
                    string lsTotalAmount = Convert.ToString(DT.Rows[0]["TotalAmount"]);
                    string NetTaxableValue = Convert.ToString(DT.Rows[0]["NetTaxableValue"]);
                    ldblTotalValue = Convert.ToDouble(DT.Rows[0]["NetTaxableValue"]);
                    string lsTCSAmount  = Convert.ToString(DT.Rows[0]["TCSAmount"]);
                    string lsSupplyType = string.Empty;
                    string lsInvSupType = string.Empty;

                    lsTotalAmount = Convert.ToString(Math.Round(Convert.ToDouble(lsTotalAmount) + Convert.ToDouble(DT.Rows[0]["TCSAmount"])));

                    string json = "{";
                    json += "\"access_token\":\"" + lsOAuthToken + "\",";
                    //json += "\"userGstin\":\"05AAABC0181E1ZE\",";
                    json += "\"userGstin\":\"@UGSTN\",";
                    json += "\"supply_type\":\"outward\",";
                    json += "\"sub_supply_type\":\"@SUBSUBTYPE\",";
                    json += "\"sub_supply_description\":\"\",";
                    json += "\"document_type\":\"@INVTYPE\",";
                    json += "\"document_number\":\"" + lsInvoiceNo + "\",";
                    json += "\"document_date\": \"" + Convert.ToDateTime(lsInvoiceDate).ToString("dd/MM/yyyy") + "\",";
                    
                    DT.Clear();
                    DT = DS.Tables[0];

                    json = json.Replace("@UGSTN", Convert.ToString(DT.Rows[0]["GSTINNO"]));

                    json += "\"gstin_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["GSTINNO"]) + "\",";
                    //json += "\"gstin_of_consignor\":\"05AAABC0181E1ZE\",";
                    json += "\"legal_name_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["FromLocationName"]) + "\",";
                    json += "\"address1_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["Address1"]) + "\",";
                    json += "\"address2_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["Address2"]) + "\",";
                    json += "\"place_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["City"]) + "\",";
                    json += "\"pincode_of_consignor\":" + Convert.ToString(DT.Rows[0]["PinCode"]) + ",";
                    json += "\"state_of_consignor\":\"" + Convert.ToString(DT.Rows[0]["StateName"]) + "\",";
                    json += "\"actual_from_state_name\":\"" + Convert.ToString(DT.Rows[0]["StateName"]) + "\",";
                    string lsFromState = Convert.ToString(DT.Rows[0]["StateName"]);
                    lsFromPincode = Convert.ToString(DT.Rows[0]["PinCode"]);
                    lsFromGSTNo = Convert.ToString(DT.Rows[0]["GSTINNO"]);

                    DT.Clear();
                    DT = DS.Tables[1];
                    json += "\"gstin_of_consignee\":\"" + Convert.ToString(DT.Rows[0]["GSTINNO"]) + "\",";
                    //json += "\"gstin_of_consignee\":\"05AAABB0639G1Z8\",";
                    json += "\"legal_name_of_consignee\":\"" + Convert.ToString(DT.Rows[0]["ToLocationName"]) + "\",";
                    DT.Clear();
                    DT = DS.Tables[2];
                    json += "\"address1_of_consignee\":\"" + Convert.ToString(DT.Rows[0]["Address1"]) + "\",";
                    json += "\"address2_of_consignee\":\"" + Convert.ToString(DT.Rows[0]["Address2"]) + "\",";
                    json += "\"place_of_consignee\":\"" + Convert.ToString(DT.Rows[0]["City"]) + "\",";
                    json += "\"pincode_of_consignee\":" + Convert.ToString(DT.Rows[0]["PinCode"]) + ",";
 
                    json += "\"state_of_supply\":\"" + lsToState + "\",";
                    json += "\"actual_to_state_name\":\"" + lsToState + "\",";
                    json += "\"transaction_type\":1,";
                    json += "\"other_value\":\"" + lsTCSAmount + "\",";
                    json += "\"total_invoice_value\":" + lsTotalAmount + ",";
                    json += "\"taxable_amount\":" + NetTaxableValue + ",";
                    json += "\"cgst_amount\":" + lsCGST + ",";
                    json += "\"sgst_amount\":"+ lsSGST + ",";
                    json += "\"igst_amount\":"+ lsIGST + ",";
                    json += "\"cess_amount\":0,";
                    json += "\"cess_nonadvol_value\":0,";

                    lsToPincode = Convert.ToString(DT.Rows[0]["PinCode"]);
                    lsToGSTNo = Convert.ToString(DT.Rows[0]["GSTINNO"]);
                    lsDlvPincode = Convert.ToString(DT.Rows[0]["PinCode"]);
                    lsDeliveryGSTNo = Convert.ToString(DT.Rows[0]["GSTINNO"]);


                    if (!lsInvoiceType.Equals("Stock Transfer") && !lsInvoiceType.Equals("Stock Transfer Rework"))
                    {
                        if (lsInvoiceType.Equals("Job Work"))
                        {
                            lsSupplyType = "Job Work";
                            lsInvSupType = "Delivery Challan";
                        }
                        else
                        {
                            lsSupplyType = "Supply";
                            lsInvSupType = "Tax Invoice";
                        }
                    }
                    else
                    {
                        if (lsFromState.ToUpper().Equals(lsToState.ToUpper()))
                        {
                               lsSupplyType = "For own Use";
                               //lsSupplyType = "For Own Use";
                               lsInvSupType = "Delivery Challan";
                        }
                        else
                        {
                            lsSupplyType = "Supply";
                            lsInvSupType = "Tax Invoice";
                        }
                    }
                    json = json.Replace("@SUBSUBTYPE", lsSupplyType);
                    json = json.Replace("@INVTYPE", lsInvSupType);
                  
                    if (lsDistance == "0")
                    {
                        lsDistance = "";
                    }

                    DT.Clear();
                    DT = DS.Tables[5].Copy();
                    json += "\"transporter_id\":\"" + Convert.ToString(DT.Rows[0]["GSTINNO"]) + "\",";
                    json += "\"transporter_name\":\"" + Convert.ToString(DT.Rows[0]["TransporterName"]) + "\",";
                    json += "\"transporter_document_number\":\"" + Convert.ToString(DT.Rows[0]["LRNo"]) + "\",";
                    json += "\"transporter_document_date\":\"" + Convert.ToDateTime(DT.Rows[0]["LRDate"]).ToString("dd/MM/yyyy") + "\",";
                    json += "\"transportation_mode\":\"road\",";
                    json += "\"transportation_distance\":\"" + lsDistance + "\",";
                    json += "\"vehicle_number\":\"" + Convert.ToString(DT.Rows[0]["VehicleNo"]) + "\",";
                    json += "\"vehicle_type\":\"Regular\",";
                    json += "\"generate_status\":1,";
                    json += "\"data_source\":\"erp\",";
                    json += "\"user_ref\":\"1232435466sdsf234\",";
                    json += "\"location_code\":\"XYZ\",";
                    json += "\"eway_bill_status\":\"ABC\",";
                    json += "\"auto_print\":\"Y\",";
                    json += "\"email\":\"" + lsBranchEmailId + "\",";
                    lsTransportGSTNo = Convert.ToString(DT.Rows[0]["GSTINNO"]);
                    lsVehicleNo = Convert.ToString(DT.Rows[0]["VehicleNo"]);
                    lsTransportName = Convert.ToString(DT.Rows[0]["TransporterName"]);
                    lsTransportCode = Convert.ToString(DT.Rows[0]["TransporterCode"]);

                    json += "\"itemList\": [";
                  



                    DT.Clear();
                    DT = DS.Tables[4];
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        string lsUOM = "";
                        if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("SETS"))
                        {
                            lsUOM = "SET";
                        }
                        else if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("METERS"))
                        {
                            lsUOM = "MTR";
                        }
                        else if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("RLS"))
                        {
                            lsUOM = "ROL";
                        }
                        else if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("ML"))
                        {
                            lsUOM = "MLT";
                        }
                        else if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("PKTS"))
                        {
                            lsUOM = "PAC";
                        }
                        else if (Convert.ToString(DT.Rows[i]["UOM"]).ToUpper().Equals("SQFT"))
                        {
                            lsUOM = "SQF";
                        }                     
                        else
                        {
                            lsUOM = Convert.ToString(DT.Rows[i]["UOM"]);
                        }
                        json += "{";
                        json += "\"product_name\":\"" + Convert.ToString(DT.Rows[i]["TariffName"]) + "\",";
                        json += "\"product_description\":\"" + Convert.ToString(DT.Rows[i]["TariffName"]) + "\",";
                        json += "\"hsn_code\":\"" + Convert.ToString(DT.Rows[i]["TariffCode"]) + "\",";
                        json += "\"quantity\":" + Convert.ToString(DT.Rows[i]["Qty"]) + ",";
                        json += "\"unit_of_product\":\"" + lsUOM + "\",";
                        json += "\"cgst_rate\":" + Convert.ToString(DT.Rows[i]["CGSTPer"]) + ",";
                        json += "\"sgst_rate\":" + Convert.ToString(DT.Rows[i]["SGSTPer"]) + ",";
                        json += "\"igst_rate\":" + Convert.ToString(DT.Rows[i]["IGSTPer"]) + ",";
                        json += "\"cess_rate\":0,";
                        json += "\"cessNonAdvol\":0,";
                        json += "\"taxable_amount\":" + Convert.ToString(DT.Rows[i]["NetTaxableValue"]) + "";
                        json += "}";

                        if (i != DT.Rows.Count - 1)
                        {
                            json += ",";
                        }
                    }
                    json += "]";
                    json += "}";
                                                         
                    if (lsTransportName.Equals(string.Empty) || lsVehicleNo.Equals(String.Empty))
                    {
                        txtTransporter.Enabled = true;
                        if (!lsTransportName.Equals(string.Empty))
                        {
                            txtTransporter.Text = lsTransportName;
                            txtTransporter.Tag = lsTransportCode;
                            txtTransporterGST.Text = lsTransportGSTNo;

                            txtTransporter.Enabled = false;

                            if (lsTransportCode.Equals("VC1664"))
                            {
                                txtTransporter.Enabled = true;
                                txtTransporter.ReadOnly = false;

                                txtTransporterGST.Enabled = true;
                                txtTransporterGST.ReadOnly = false;
                            }
                            else
                            {
                                txtTransporter.ReadOnly = true;
                                txtTransporterGST.Enabled = false;
                            }

                            txtVehicleNo.Focus();
                        }

                        if (!lsVehicleNo.Equals(string.Empty))
                        {
                            txtTransporter.Focus();
                            txtVehicleNo.Text = lsVehicleNo;
                        }

                        lpGetTransporterDetails(aInvoiceType, aInvoiceNo, aInvoiceDate);
                        return;
                    }


                    if (lsFromState.Equals(lsToState) && (lsInvoiceType.ToUpper().Equals("TAXABLE") || lsInvoiceType.ToUpper().Equals("PURCHASE RETURN")))
                    {
                        if (ldblTotalValue < 40000)
                        {
                            this.Cursor = Cursors.Default;
                            if (MessageBox.Show("Inter-State Sale, eWayBill not required for this value!" + Environment.NewLine + "Still you want to generate?" + Environment.NewLine + "Yes - Continue, No - Cancel", "eWaybill", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No)
                            {
                                return;
                            }
                        }
                    }

                    if (lsFromGSTNo.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("From Location GST Number not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }


                    if (lsToGSTNo.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("To Location GST Number not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    if (lsDeliveryGSTNo.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("Delivery Location GST Number not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

               
                    if (lsFromPincode.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("From Location Pincode not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    if (lsToPincode.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("To Location Pincode not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    if (lsDlvPincode.Equals(string.Empty))
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("Delivery Location Pincode not found ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    if (lsVehicleNo.Equals(string.Empty) || lsVehicleNo.Length < 5)
                    {
                        this.Cursor = Cursors.Default;
                        MessageBox.Show("Vehicle number is empty / invalid ", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    DT.Clear();

                    var httpWebRequest = (HttpWebRequest)WebRequest.Create("https://pro.mastersindia.co/ewayBillsGenerate");
                    httpWebRequest.ContentType = "application/json";
                    httpWebRequest.Method = "POST";
                    //httpWebRequest.Headers.Add("X-cleartax-auth-token", "ea7ff35b-4688-4b1b-98dd-ea3c09d56fe2");

                    httpWebRequest.ContentLength = json.Length;
                    using (Stream requestStream = httpWebRequest.GetRequestStream())
                    {
                        byte[] postBuffer = Encoding.ASCII.GetBytes(json);
                        requestStream.Write(postBuffer, 0, postBuffer.Length);
                    }
                    using (HttpWebResponse response = (HttpWebResponse)httpWebRequest.GetResponse())
                    {
                        using (Stream responseStream = response.GetResponseStream())
                        {
                            using (StreamReader responseReader = new StreamReader(responseStream))
                            {
                                string jsonResilt = responseReader.ReadToEnd();
                                //MessageBox.Show(jsonResilt, "Result", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                
                                //JObject ojObject = JObject.Parse(jsonResilt);
                                //JObject ojObject1 = (JObject)ojObject["results"];
                                //JValue jvalStatus = (JValue)ojObject1["status"];
                                string lsStatus = "";//Convert.ToString(jvalStatus.Value);
                                string lsEWBNo = string.Empty;
                                if (lsStatus.ToUpper().Equals("SUCCESS"))
                                {
                                    //JObject ojObject2 = (JObject)ojObject1["message"];
                                    //JValue jval1URL = (JValue)ojObject2["url"];
                                    //string lsURL = Convert.ToString(jval1URL.Value);
                                    //grdPrint.Rows[grdPrint.CurrentRow.Index].Cells[8].Value = lsURL;
                                    //lsGURL = lsURL;
                           
                                    //JValue jval1EWB = (JValue)ojObject2["ewayBillNo"];
                                    //lsEWBNo = Convert.ToString(jval1EWB.Value);
                                }
                                  
                                if (lsStatus.ToUpper().Equals("SUCCESS"))
                                {
                                    this.Cursor = Cursors.Default;
                                    //jval = (JValue)ojObject["ewb_number"];
                                    //string lsEWBNo = Convert.ToString(jval.Value);
                                   // DT = BL.UpdateEWBNo(TxtLocCode.Text, aInvoiceNo, lsEWBNo, lsGURL, lsStatus, "NEW", MdlAuto.StrUserName);
                                    MessageBox.Show("EWB Generated Successfully " + Environment.NewLine + lsEWBNo, "SUCCESS", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    grdPrint.Rows[grdPrint.CurrentRow.Index].Cells[5].Value = lsEWBNo;
                                    txtTransporter.Text = string.Empty;
                                    txtTransporter.Tag = string.Empty;
                                    txtTransporterGST.Text = string.Empty;
                                    txtVehicleNo.Text = string.Empty;
                                }
                                else
                                {
                                    this.Cursor = Cursors.Default;
                                    //JValue jvalAlert = (JValue)ojObject1["message"];
                                    //JValue jvalAlert = (JValue)ojObject1["alert"];
                                    string lsError = "";// Convert.ToString(jvalAlert.Value);

                                    

                                    //jval = (JValue)ojObject["alert"];
                                    //string lsError = Convert.ToString(lsAlert.Value);
                                    //DT = BL.UpdateEWBNo(TxtLocCode.Text, aInvoiceNo, string.Empty, string.Empty, lsStatus + " | " + lsError, "NEW", MdlAuto.StrUserName);

                                    if (lsError.Contains("The distance between the given pincodes"))
                                    {
                                        //pnlDistance.Visible = true;
                                        //txtCancelResCode.Text = lsFromPincode;
                                        txtCanRsnRemarks.Text = lsToPincode;
                                        lpGetDistance(aInvoiceType, aInvoiceNo, aInvoiceDate);
                                        return;
                                    }

                                    MessageBox.Show("ERROR " + Environment.NewLine + lsError, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                                }
                            }
                        }
                    }
                }
                this.Cursor = Cursors.Default;
            }
            catch (WebException wex)
            {
                this.Cursor = Cursors.Default;
                using (var errorResponse = (HttpWebResponse)wex.Response)
                {
                    using (var reader = new StreamReader(errorResponse.GetResponseStream()))
                    {
                        string error = reader.ReadToEnd();
                        error = error.Replace("{", Environment.NewLine);
                        error = error.Replace("}", Environment.NewLine);
                        MessageBox.Show("ERROR " + Environment.NewLine + error, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }


      

       

      


     

        private void txtTransporter_DoubleClick(object sender, EventArgs e)
        {
            TransporterCallsearch();
        }

        private void txtTransporter_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                TransporterCallsearch();
                e.Handled = true;
            }
        }

        private void txtTransporter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.F1)
            {
                TransporterCallsearch();
                e.Handled = true;
            }
        }

        private void TransporterCallsearch()
        {
            try
            {
                Callsearch("Transporter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceEwayBill");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPopUpClose_Click(object sender, EventArgs e)
        {
            pnlTransporter.Visible = false;
        }

        public void Clr()
        {
            txtTransporter.Clear();
            txtTransporterGST.Clear();
            txtVehicleNo.Clear();
            txtReasonRemarks.Clear();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                string strRsnCode = string.Empty;

                //if (txtTransporter.Text.Equals(string.Empty))
                //{
                //    MessageBox.Show("Select Transporter", "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                //    txtTransporter.Focus();
                //    return;
                //}

                if (txtVehicleNo.Text.Equals(string.Empty))
                {
                    MessageBox.Show("Vehicle Number is empty", "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    txtTransporter.Focus();
                    return;
                }
                if (cmbReasonCode.Visible == true)
                {
                    if (cmbReasonCode.Text == "")
                    {
                        MessageBox.Show("Reason Code should not be empty.");
                       // label13.Visible = true;
                        cmbReasonCode.Focus();
                        return;
                    }
                    else
                    {

                        if (cmbReasonCode.Text == "Due to Break Down")
                        {
                            strRsnCode = "1";
                        }

                        label1.Visible = false;
                    }
                }
                if (groupBox2.Visible == true)
                {
                    if (TxtPortName.Text == "")
                    {
                        MessageBox.Show("Port Name should not be empty");
                        TxtPortName.Focus();
                        return;
                    }
                    if (TxtPortPincode.Text == "")
                    {
                        MessageBox.Show("Port Pincode should not be empty");
                        TxtPortPincode.Focus();
                        return;
                    }
                }

                if (txtReasonRemarks.Visible == true)
                {
                    if (txtReasonRemarks.Text == "")
                    {
                        MessageBox.Show("Enter the Reason.");
                        txtReasonRemarks.Focus();
                        return;
                    }
                }

                if (txtDistanceKms.Text == "")
                {
                   
                        MessageBox.Show("Distance should not be empty.");
                        txtDistanceKms.Focus();
                        return;
                   
                }
                DataTable DT = new DataTable();
                pnlTransporter.Visible = false;
                string flag = string.Empty;
           
                int distan = 0;

                if (lsFromSec == "UpdateInvIRN")
                {
                    flag = "UpdateInvIrnNo";
                   
                }
                else if (lsFromSec == "UpdateEWB")
                {
                    flag = "UpdateEWB";
                }
             

                if (txtDistanceKms.Text != "")
                {
                    distan = Convert.ToInt32(txtDistanceKms.Text.ToString());
                }

                DT = BL.UpdateEWBTransport(lblInvoiceNo.Text, lblTransPortCode.Text.ToString(), txtTransporter.Text, 
                    txtVehicleNo.Text.ToString().Trim(), cmbTransportMode.Text,strRsnCode.ToString(),txtReasonRemarks.Text.ToString(),
                    lblEwBNo.Text.ToString(),flag,distan,type,lblPortCode.Text.ToString(),TxtPortPincode.Text.ToString(),lblCountryCode.Text.ToString(),
                    txtTransporterGST.Text.ToString());
             
                if (DT.Rows.Count > 0)
                {
                    if (Convert.ToString(DT.Rows[0][0]).Equals("SUCCESS"))
                    {
                        
                        this.Cursor = Cursors.Default;
                        pnlTransporter.Visible = false;
                        MessageBox.Show("Transport details updated successfully", "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        if (lsFromSec.Equals("UpdateEWB"))
                        {

                            string strInsert = "Update";

                            FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                           string str = "\"" + strInsert + "\"" + " " + "\"" + lblEwBNo.Text.ToString() + "\"";


                          

                            System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);
                           
                        }
                        else if (lsFromSec.Equals("UpdateInvIRN")) 
                        {
                            string strInsert = "UpdateInvIRN";

                            FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                            string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblIrnnum.Text.ToString() + "\"";

                            //string str = '"' + strInsert + '"' + " " + '"' + lsInvoiceNo + '"';

                            System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);
                        }
                        else if (lsFromSec.Equals("GenInvoiceIRNno"))
                        {
                            string strInsert = "GenInvoiceIRN";

                            FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                            string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblIrnnum.Text.ToString() + "\"";

                            //string str = '"' + strInsert + '"' + " " + '"' + lsInvoiceNo + '"';

                            System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);
                        }
                       

                    }
                    Clr();
                    lblEwBNo.Text = "";
                    lblInvoiceNo.Text = "";
                    txtTransporter.Text = string.Empty;
                    txtTransporterGST.Text = string.Empty;
                    txtVehicleNo.Text = string.Empty;
                    cmbTransportMode.Text = "";
                    cmbReasonCode.Text = "";
                    txtReasonRemarks.Text = "";
                    lblIrnnum.Text = "";
                    lblTransPortCode.Text = string.Empty;
                    
                   
                }
                else
                {
                    this.Cursor = Cursors.Default;
                    MessageBox.Show("Error something went wrong", "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show("Error : " + ex.Message, "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //Do Nothing
            }
        }

        private void lpGetTransporterDetails(string aInvoiceType, string aInvoiceNo, string aInvoiceDate)
        {
            this.Cursor = Cursors.Default;
            lblInvoiceType.Text = aInvoiceType;
            lblInvoiceNo.Text = aInvoiceNo;
            lblInvoiceDate.Text = aInvoiceDate;

            lblTransporterTitle.Text = "Transporter Details - " + aInvoiceNo;
            pnlTransporter.Visible = true;
            txtTransporter.Focus();
            
        }


        private void lpGetDistance(string aInvoiceType, string aInvoiceNo, string aInvoiceDate)
        {
            this.Cursor = Cursors.Default;
            lblDisInvoiceType.Text = aInvoiceType;
            lblDisInvoiceNo.Text = aInvoiceNo;
            lblDisInvoiceDate.Text = aInvoiceDate;

            lblDisTitle.Text = "Enter Distance - " + aInvoiceNo;
            pnlCancel.Visible = true;
         
        }

        private void btnDisPopUpClose_Click(object sender, EventArgs e)
        {
            pnlCancel.Visible = false;
        }

     

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceEwayBill");
                FrmV.Show(this);

                //btnSuccessEBill.Enabled = true;
                //btnErrorInvoice.Enabled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceEwayBill");
                    FrmV.Show(this);

                    //btnSuccessEBill.Enabled = false;
                    //btnErrorInvoice.Enabled = false;
                }
                else
                {
                    MessageBox.Show("Please Select the Location Code.");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnSuccessEBill_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Location code should not be empty");
                return;
            }

            strProcess = "SuccessEBill";
            lpLoadInvoices();
        }

        private void btnErrorInvoice_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Location code should not be empty");
                return;
            }


            strProcess = "ErrorInvoice";
            lpLoadInvoices();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocationName.Clear();
            txtInvoiceNo.Clear();
            //btnSuccessEBill.Enabled = true;
           // btnErrorInvoice.Enabled = true;
            grdPrint.Rows.Clear();
        }

        private void cmbReasonCode_SelectedIndexChanged(object sender, EventArgs e)
        {
            string strUpdateReason = string.Empty;
            if (cmbReasonCode.Text == "Due to Break Down")
            {
                strUpdateReason = "1";
            }
            
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            try 
            {
                string strRsnCode = string.Empty;
                if (cmbRsnCode.Text.Equals(string.Empty) || cmbRsnCode.Text=="-Select-")
                {
                    MessageBox.Show("The Reason Code should not be empty", "ReasonCode", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    cmbRsnCode.Focus();
                    return;
                }

                if (txtCanRsnRemarks.Text == "")
                {
                    MessageBox.Show("Reason Remarks is empty", "ReasonRemarks", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    txtCanRsnRemarks.Focus();
                    return;
                }

                DataTable DT = new DataTable();
                 string flag=string.Empty;

                if (cmbRsnCode.Text == "Duplicate")
                {
                    lblcanRsnCode.Text = "1";
                }
                else if (cmbRsnCode.Text == "Order Cancelled")
                {
                    lblcanRsnCode.Text = "2";
                }
                else if (cmbRsnCode.Text == "Data Entry Mistake")
                {
                    lblcanRsnCode.Text = "3";
                }
                else if (cmbRsnCode.Text == "Others")
                {
                    lblcanRsnCode.Text = "4";
                }
                
                if(lsFromSec.ToString()=="CanIrnEWB")
                {
                    flag="CanIrnEWB";
                }
                else if(lsFromSec.ToString()=="CanInvIrnNo")
                {
                    flag="CanInvIrnNo";
                }

                DT = BL.CancelEWBTransport(lblInvoiceNo.Text,lblcanRsnCode.Text.ToString(), txtCanRsnRemarks.Text.ToString(), lblEwBNo.Text.ToString(),flag);
             
                if (DT.Rows.Count > 0)
                {
                    if (Convert.ToString(DT.Rows[0][0]).Equals("SUCCESS"))
                    {

                        this.Cursor = Cursors.Default;
                        pnlTransporter.Visible = false;
                  
                       // MessageBox.Show("Cancelled this EwbNo", "EwbNo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        if (lsFromSec.Equals("CanIrnEWB"))
                        {

                            string strInsert = "CancelIrnEwBill";

                            FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                           // string str = "\"" + strInsert + "\"" + " " + "\"" + lblEwBNo.Text.ToString() + "\"";

                            string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblEwBNo.Text.ToString() + "\"";

                            System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);

                        }
                        else if (lsFromSec.Equals("CanInvIrnNo"))
                        {
                            string strInsert = "CancelInvIRN";

                            FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                            string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblIrnnum.Text.ToString() + "\"";

                            System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);
                        }

                    }
                   
                }
                else
                {
                    this.Cursor = Cursors.Default;
                    MessageBox.Show("Error something went wrong", "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }


                Clr();
                lblEwBNo.Text = "";
                pnlCancel.Visible = false;
                txtCanRsnRemarks.Text = "";
                cmbRsnCode.Text = "";

            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show("Error : " + ex.Message, "Transporter", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //Do Nothing
            }
        }

        private void cmbRsnCode_SelectedIndexChanged(object sender, EventArgs e)
        {
            lblcanRsnCode.Text = string.Empty;

            if(cmbReasonCode.Text=="Duplicate")
            {
                
                lblcanRsnCode.Text = "1";
            }
            else if(cmbReasonCode.Text=="Order Cancelled")
            {
                lblcanRsnCode.Text = "2";
            }
            else if(cmbReasonCode.Text=="Data Entry Mistake")
            {
                lblcanRsnCode.Text = "3";
            }
            else if (cmbReasonCode.Text == "Others")
            {
                lblcanRsnCode.Text = "4";
            }
        }

        private void txtTransporter_TextChanged(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Location Code should not be empty.");
                return;
            }
            else
            {
                strProcess = "GenIrnInvoiceNoAll";
            }
            if (TxtLocCode.Text != "" && txtInvoiceNo.Text != "")
            {
                strProcess = "GenIrnInvoiceNo";
            }
            lpLoadInvoices();
        }

        private void TxtCountryName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("CountryCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CountryName");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
            }
        }

        private void TxtPortName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("PortCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PortName");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
            }
        }

     
    }
}
