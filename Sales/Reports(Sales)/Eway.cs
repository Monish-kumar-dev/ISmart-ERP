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
namespace SWOT_MFG
{

    public partial class Eway : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        string strProcess = string.Empty;
                string lsFromSec = string.Empty;
                BarcodeGenerator BG = new BarcodeGenerator();
                Byte[] Barcode;
                Byte[] Barcode2;
        public Eway()
        {
            InitializeComponent();
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocCode.Text=FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "DcNo":
                        txtInvoiceNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                //Do Nothing
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                string Status, Part;
                switch (_strOpt)
                {
                    case "Location":

                         String StrSql = "SELECT distinct b.LocationCode , B.LocationName FROM  Tbl_Location B ";
                        SW.SWComSearch(StrSql, "Location", "b.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "DcNo":

                        if (CBOTYPE.Text == "Customer")
                        {
                            String StrSql1 = "SELECT distinct a.dcno,a.dcdt FROM  tbl_dchd a ";
                            SW.SWComSearch(StrSql1, "DcNo", "a.dcno", "a.dcdt", this, "where", "DC No", "DC Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CBOTYPE.Text == "SubContractor")
                        {
                            String StrSql1 = "SELECT distinct a.DesMemoNo,a.DesMemoDate FROM  tbl_scdchd a ";
                            SW.SWComSearch(StrSql1, "DcNo", "a.DesMemoNo", "a.DesMemoDate", this, "where", "DC No", "DC Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else
                        {
                            String StrSql1 = "SELECT distinct a.DcNo,a.DcDate FROM  tbl_retdchd a ";
                            SW.SWComSearch(StrSql1, "DcNo", "a.DcNo", "a.DcDate", this, "where", "DC No", "DC Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Eway");
            FrmV.Show(this);
        }

        private void txtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DcNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Eway");
            FrmV.Show(this);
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
            lpLoadDC();
        }

        private void lpLoadInvoices()
        {
            try
            {

                this.Cursor = Cursors.WaitCursor;
                grdPrint.Rows.Clear();
                DataTable DT = new DataTable();
                string strEBillNo1 = string.Empty;

                DT = BL.DcEwbRefIdReport(txtInvoiceNo.Text.ToString(), TxtLocCode.Text, MdlAuto.StrAccYear, dtpFromDate.Value.ToString("dd-MM-yyyy"), dtpToDate.Value.ToString("dd-MM-yyyy"), strProcess);

                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        grdPrint.Rows.Add();
                        grdPrint.Rows[i].Cells[0].Value = CBOTYPE.Text;
                        grdPrint.Rows[i].Cells[1].Value = Convert.ToString(DT.Rows[i]["DCNo"]);
                        grdPrint.Rows[i].Cells[2].Value = Convert.ToDateTime(DT.Rows[i]["DCDt"]).ToString("ddMMyyyy");
                        grdPrint.Rows[i].Cells[3].Value = Convert.ToString(DT.Rows[i]["CustomerName"]);
                        grdPrint.Rows[i].Cells[18].Value = Convert.ToString(DT.Rows[i]["CustCode"]);
                        
            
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

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            txtInvoiceNo.Clear();
            TxtLocCode.Clear();
            TxtLocationName.Clear();
            CBOTYPE.SelectedIndex = - 1;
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


            if (grdPrint.CurrentCell.ColumnIndex == 13)
            {

                string lsInvoiceType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                string lsInvoiceIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);


                if (lsInvoiceIrnNo == "")
                {
                    lsAction = "Generate";

                    lsFromSec = "GenDcEwb";


                    if (MessageBox.Show("Do you want to " + lsAction + " EwayBillNo?", this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    {

                        if (lsInvoiceNo.Equals(string.Empty))
                        {
                            MessageBox.Show("DC No. is empty", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }

                        //if (lsInvoiceType == "DBN")
                        //{
                        //    strInsert = "GenDebitNoteIRN";
                        //}
                        //else if (lsInvoiceType == "CRN")
                        //{
                        //    strInsert = "GenCreditNoteIRN";
                        //}
                        //else
                        //{
                            strInsert = "GenDcEwb";
                        //}
                        FileInfo config_file = new FileInfo(String.Format(@"{0}bin\IsmartEwbillWebApi\bin\Debug\IsmartEwbillWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));

                        string str = "\"" + strInsert + "\"" + " " + "\"" + lblInvoiceNo.Text.ToString() + "\"" + " " + "\"" + lblIrnnum.Text.ToString() + "\"";

                        //string str = '"' + strInsert + '"' + " " + '"' + lsInvoiceNo + '"';

                        System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);

                                             

                    }
                    else
                    {
                        pnlTransporter.Visible = false;
                    }

                }
                else if (lsInvoiceIrnNo != "")
                {
                    MessageBox.Show("Already EwayBill generated.");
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

                strProcess = "GenIrnInvoiceNoAll";

                lpLoadDC();
                //lpLoadInvoices();
            }



            if (grdPrint.CurrentCell.ColumnIndex == 17)
            {

                string Cym_Inv_Format = string.Empty;
                string lsInvoiceType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);
                string lsInvoiceNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);
                lblInvoiceNo.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[1].Value);

                string lsIrnNo = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);
                lblIrnnum.Text = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value);

                string lsType = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[0].Value);

                string custCode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[18].Value);

                string accyr = MdlAuto.StrAccYear;

                strProcess = "Report";

                string NewLine = "\t";
                string strQRcode = "";
                string strQRcode1 = "";
       
                //if (CBOTYPE.Text == "Customer")
                //{
                    string DATE=Convert.ToDateTime(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[8].Value).ToString("MM/dd/yyyy");

                    string DATE1 = Convert.ToDateTime(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[7].Value).ToString("MM/dd/yyyy");

                    string name = "EwayBillNo:";

                    string date = "EwayBillDate:";

                    string vdate = "EwayBillValiDate:";

                    strQRcode = name + Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value) + '\n' + date + DATE1 + '\n' + vdate + DATE;

                //}

                //else if (CBOTYPE.Text == "SubContractor")
                //{
                //    string DATE = Convert.ToDateTime(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[8].Value).ToString("MM/dd/yyyy");

                //    strQRcode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value) + '/' + Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[7].Value) + '/' + DATE;
                //}

                //else
                //{
                //    string DATE = Convert.ToDateTime(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[8].Value).ToString("MM/dd/yyyy");


                //    strQRcode = Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[5].Value) + '/' + Convert.ToString(grdPrint.Rows[grdPrint.CurrentCell.RowIndex].Cells[7].Value) + '/' + DATE;
                //}

                    
                if (lsIrnNo != "")
                {

                    SqlConnection con = SW.SwotConnection();

                    try
                    {
                        if (lsInvoiceType == "DC")
                        {

                            Barcode = BG.Encode(strQRcode, picEncodedBarCode.Height + 200, picEncodedBarCode.Width + 200, "QR", picEncodedBarCode);

                     
                                if (PrintDetails != "")
                                {
                                    Barcode2 = BG.Encode(PrintDetails, picPrintDetails.Height + 200, picPrintDetails.Width + 200, "QR", picPrintDetails);

                                }
                                con.Open();
                                string SQL;

                                SQL = "Update tbl_dchd Set SignedQRCodeimg = @Image Where DCNo = '" + lblInvoiceNo.Text.ToString() + "'";

                                SqlCommand cmd1 = new SqlCommand(SQL, con);
                                cmd1.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode == null ? -1 : Barcode.Length).Value = Barcode ?? (object)DBNull.Value;
                                cmd1.Parameters.Add("@Image2", SqlDbType.VarBinary, Barcode2 == null ? -1 : Barcode2.Length).Value = Barcode2 ?? (object)DBNull.Value;
                                cmd1.ExecuteNonQuery();
                                con.Close();


                                con.Open();

                            
                        }
                        else
                        {
                            Barcode = BG.Encode(strQRcode, picEncodedBarCode.Height + 200, picEncodedBarCode.Width + 200, "QR", picEncodedBarCode);


                            if (PrintDetails != "")
                            {
                                Barcode2 = BG.Encode(PrintDetails, picPrintDetails.Height + 200, picPrintDetails.Width + 200, "QR", picPrintDetails);

                            }
                            con.Open();

                            string SQL;
                            SQL = "Update tbl_scdchd Set SignedQRCodeimg = @Image Where DesMemoNo = '" + lblInvoiceNo.Text.ToString() + "'";


                            SqlCommand cmd2 = new SqlCommand(SQL, con);
                            cmd2.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode == null ? -1 : Barcode.Length).Value = Barcode ?? (object)DBNull.Value;
                            cmd2.Parameters.Add("@Image2", SqlDbType.VarBinary, Barcode2 == null ? -1 : Barcode2.Length).Value = Barcode2 ?? (object)DBNull.Value;
                            cmd2.ExecuteNonQuery();
                            con.Close();
                        }
                            MessageBox.Show("Report Generated");


                            if (lsInvoiceType == "DC")
                            {
                                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    string strFormula = "({tbl_dchd.DCNo} = '" + lblInvoiceNo.Text.ToString() + "')";

                                    FrmRptView frmrep1 = new FrmRptView("Reports//DC.rpt", strFormula, "all", "", "", 0, "");
                                    frmrep1.Show();

                                }

                            }

                            else
                            {
                                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    string strFormula = "({tbl_scdchd.DesMemoNo} = '" + lblInvoiceNo.Text.ToString() + "')";

                                    FrmRptView frmrep1 = new FrmRptView("Reports//SCDC.rpt", strFormula, "all", "", "", 0, "");
                                    frmrep1.Show();

                                }
                            }

                            //if (lsInvoiceType == "DBN")
                            //{
                            //}
                            //else if (lsInvoiceType == "CRN")
                            //{
                            //}
                            //else
                            //{
                            //    if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //    {
                            //        string strFormula = "({ewaypnding.dcno} = '" + lblInvoiceNo.Text.ToString() + "')";

                            //        FrmRptView frmrep1 = new FrmRptView("Reports//Ewaybill.rpt", strFormula, "all", "", "", 0, "");
                            //        frmrep1.Show();

                            //    }
                            //}
                            //return;

                        

                        //if (strQRcode1 != "")
                        //{
                        //    con.Open();

                        //    Barcode3 = BG.Encode(strQRcode1, picEncodedBarCode.Height + 200, picEncodedBarCode.Width + 200, "QR", picEncodedBarCode);

                        //    SqlCommand cmd2 = new SqlCommand("Update tbl_ExportInvHd Set SignedQRCodeimg = @Image Where ExportInvoiceNo = '" + lblInvoiceNo.Text.ToString() + "'", con);
                        //    cmd2.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode3 == null ? -1 : Barcode3.Length).Value = Barcode3 ?? (object)DBNull.Value;
                        //    //cmd2.Parameters.Add("@Image", SqlDbType.Image).Value = Barcode3;
                        //    cmd2.ExecuteNonQuery();
                        //    con.Close();


                        //    MessageBox.Show("Report Generated");
                        //    if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        string strFormula = "({Tbl_InvoiceHd1.InvoiceNo} = '" + lblInvoiceNo.Text.ToString() + "')";

                        //        FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                        //        frmrep1.Show();

                        //    }
                        //    return;
                        //}

                    }
                    catch (Exception ex)
                    {
                    }
                }

                else
                {
                    MessageBox.Show("EwbNo is not Generated.");
                    return;
                }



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
                strProcess = "DC";
            }
            else
            {
                strProcess = "All";
            }


            lpLoadDC();
        }

        private void lpLoadDC()
        {
            try
            {

                this.Cursor = Cursors.WaitCursor;
                grdPrint.Rows.Clear();
                DataTable DT = new DataTable();
                string strEBillNo1 = string.Empty;

                DT = BL.DcEwbRefIdReport(txtInvoiceNo.Text.ToString(), TxtLocCode.Text, MdlAuto.StrAccYear, dtpFromDate.Value.ToString("dd-MM-yyyy"), dtpToDate.Value.ToString("dd-MM-yyyy"), strProcess);

                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        grdPrint.Rows.Add();
                        grdPrint.Rows[i].Cells[0].Value = Convert.ToString(DT.Rows[i]["Dctype"]);
                        grdPrint.Rows[i].Cells[1].Value = Convert.ToString(DT.Rows[i]["DcNo"]);
                        grdPrint.Rows[i].Cells[2].Value = Convert.ToDateTime(DT.Rows[i]["Dcdate"]).ToString("ddMMyyyy");
                        grdPrint.Rows[i].Cells[3].Value = Convert.ToString(DT.Rows[i]["CustomerName"]);
                        //grdPrint.Rows[i].Cells[4].Value = Convert.ToString(DT.Rows[i]["Irn"]);
                        grdPrint.Rows[i].Cells[5].Value = Convert.ToString(DT.Rows[i]["Ewaybillno"]);
                        //grdPrint.Rows[i].Cells[6].Value = Convert.ToString(DT.Rows[i]["eRefId"]);
                        grdPrint.Rows[i].Cells[7].Value = Convert.ToString(DT.Rows[i]["Ewaybilldate"]);
                        grdPrint.Rows[i].Cells[8].Value = Convert.ToString(DT.Rows[i]["Validate"]);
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

    }
}
