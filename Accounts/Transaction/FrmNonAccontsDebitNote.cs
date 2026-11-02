using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Text.RegularExpressions;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmNonAccontsDebitNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo,SupIncNo;                    
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        DataTable dtDebitDet = new DataTable();
        DataTable DtAccountDet = new DataTable();
        DataTable DtCost = new DataTable();
        String LState = "", VState = "";
        String StateCode = "";// For GST
        SqlConnection con;
        string allow = "";
        string FlagG = "DN";
        double BillValue = 0.0;

        public 
            FrmNonAccontsDebitNote()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            EnterLeave();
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

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (StrAction == "Save")
                        {
                            if (chktcs.Checked == true)
                            {
                                //TxtDebitNoteNo.Visible = false;
                                //TxtTcsNoteno.Visible = true;
                                FlagG = "DN";
                                TxtDebitNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                if (SW.SWValidateDate(Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("MM/dd/yyyy")) == false)
                                {
                                    TxtDebitNoteDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                                    txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                    string strmaxdate = "";
                                    strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "", "");
                                    if (strmaxdate.ToString() != "")
                                        TxtDebitNoteDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                                }



                                if (MdlAuto.AccSerialNo == 0)
                                {
                                    IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "TCSIncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                else if (MdlAuto.AccSerialNo == 1)
                                {
                                    IntIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "TCSIncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                // txtCodeGen.Text = "T000" + IntIncNo;
                                TxtDebitNoteNo.Text = "TCS" + Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                                txtvoucherType.Text = "General";
                            }


                            else if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary"))
                            {

                                FlagG = "DN";
                                TxtDebitNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                if (SW.SWValidateDate(Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("MM/dd/yyyy")) == false)
                                {
                                    TxtDebitNoteDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                                    txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                    string strmaxdate = "";
                                    strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "", "");
                                    if (strmaxdate.ToString() != "")
                                        TxtDebitNoteDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                                }


                                if (MdlAuto.AccSerialNo == 0)
                                {
                                    SupIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "SupIncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                else if (MdlAuto.AccSerialNo == 1)
                                {
                                    SupIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "SupIncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);

                                }

                                txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                // txtCodeGen.Text = "T000" + IntIncNo;
                               // TxtDebitNoteNo.Text = "S" + Convert.ToString(string.Format("{0:D4}", SupIncNo)) + FlagG;
                                //Check for RAMS
                                //MessageBox.Show(SW.AccountYear().Substring(2, 2));
                                //MessageBox.Show (SW.AccountYear().Substring(7, 2));

                                if (MdlAuto.CompanyName == "RAMS ENGINEERING INDUSTRIES")
                                {
                                    TxtDebitNoteNo.Text = "CDNG" + SW.AccountYear().Substring(2, 2) + SW.AccountYear().Substring(7, 2) + Convert.ToString(string.Format("{0:D4}", SupIncNo));
                                }
                                else
                                {
                                    TxtDebitNoteNo.Text = "S" + Convert.ToString(string.Format("{0:D4}", SupIncNo)) + FlagG;
                                }
                                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                                txtvoucherType.Text = "General";
                            }

                            else
                            {
                                FlagG = "DN";
                                TxtDebitNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                                if (SW.SWValidateDate(Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("MM/dd/yyyy")) == false)
                                {
                                    TxtDebitNoteDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                                    txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                    string strmaxdate = "";
                                    strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "", "");
                                    if (strmaxdate.ToString() != "")
                                        TxtDebitNoteDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                                }
                                txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");


                                //IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                if (MdlAuto.AccSerialNo == 0)
                                {
                                    //IntIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                    IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                else if (MdlAuto.AccSerialNo == 1)
                                {
                                    IntIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }

                                TxtDebitNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                                txtvoucherType.Text = "General";
                            }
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
        private void CodeGennew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    if (TxtLocationCode.Text != "")
                    {

                        if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary"))
                        {

                            FlagG = "DN";
                            //TxtDebitNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtDebitNoteDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                                txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                string strmaxdate = "";
                                strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "", "");
                                if (strmaxdate.ToString() != "")
                                    TxtDebitNoteDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                            }



                            if (MdlAuto.AccSerialNo == 0)
                            {
                                SupIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "SupIncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);

                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                SupIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "SupIncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);

                            }
                            txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                            // txtCodeGen.Text = "T000" + IntIncNo;
                            TxtDebitNoteNo.Text = "S" + Convert.ToString(string.Format("{0:D4}", SupIncNo)) + FlagG;
                            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                            txtvoucherType.Text = "General";
                        }
                        else if (chktcs.Checked == false)
                        {
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("MM/dd/yyyy")) == true)
                            {

                                FlagG = "DN";
                                txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                                //IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                if (MdlAuto.AccSerialNo == 0)
                                {
                                    IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                else if (MdlAuto.AccSerialNo == 1)
                                {
                                    IntIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                                }
                                TxtDebitNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                            }
                            else
                            {
                                TxtDebitNoteDate.Text = "";
                                MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                            }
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
                    DeleteTable();
                    InsertTable(StrFlagtype);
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

        private void InsertTable(string FlagType)
        {
            try
            {
               // CodeGen();
                Stringcheck();

                //if (StrAction == "Save")
                //{

                //    FlagG = "DN";
                //    txtCodeGen.Text = Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM");
                //    if (MdlAuto.AccSerialNo == 0)
                //    {
                //        IntIncNo = SW.SWGetMaxCodeThree("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                //    }
                //    else if (MdlAuto.AccSerialNo == 1)
                //    {
                //        IntIncNo = SW.SWGetMaxCode1("Tbl_DebitNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                //    }
                //    TxtDebitNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                //}


                
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtData2 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                DataTable DtAllocate2 = new DataTable();
                DataTable DtAllocate3 = new DataTable();
                string com;
                int Chki = 0;
                if (MdlAuto.CompanyName == "RAMS ENGINEERING INDUSTRIES") 
                {
                    com = TxtDebitNoteNo.Text;// +'/' + TxtAccountYear.Text;
                }
                else
                {
                     com = TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text;// +'/' + TxtAccountYear.Text;
                }
                    
                    DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                DtData.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtData.Columns.Add(new DataColumn("SelectCheck", typeof(string)));

                DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillAmount", typeof(string)));

                DtData.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("DebitAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Balance", typeof(string)));

                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData.Columns.Add(new DataColumn("GSTPercentage", typeof(string)));
                DtData.Columns.Add(new DataColumn("CGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("IGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("GSTTaxCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("CGSTAccCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGSTAccCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("IGSTAccCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("TCSAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Description", typeof(string)));
                DtData.Columns.Add(new DataColumn("HSNNO", typeof(string)));

              
                for (int i = 0; i < GrdDebitNote.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    
                        if (StrAction == "Save")
                        {
                            if (CmbType.Text == "Invoice In Order")
                            {
                                if (ChkInnerData(DtData, Convert.ToString(GrdDebitNote.Rows[i].Cells[1].Value), "DtData") == true)
                                {
                                    com = com;
                                }
                                else
                                {
                                    com = TxtLocationCode.Text + txtCodeGen.Text + Convert.ToString(string.Format("{0:D5}", IntIncNo + Chki)) + FlagG;
                                    Chki++;
                                }
                            }
                            else
                            {
                                com = com;
                            }
                        }
                        else
                        {
                            DRow["DebitNoteNo"] = com;
                        }
                    

                    DRow["DebitNoteNo"] = Convert.ToString(com);
                    DRow["AgainstRef"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value);
                    DRow["BillNo"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[1].Value);

                    DRow["BillDate"] = Convert.ToDateTime(GrdDebitNote.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy");
                    DRow["BillAmount"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[3].Value);
                    DRow["BalanceAmount"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[4].Value);
                   // DRow["SelectCheck"] = Convert.ToInt16(GrdDebitNote.Rows[i].Cells[5].Value);
                    DRow["DebitAmount"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[6].Value);
                    DRow["Balance"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[7].Value);
                    DRow["CrDr"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[8].Value);
                    DRow["VoucherNo"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[9].Value);
                    DRow["CGST"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["CGST"].Value);
                    DRow["SGST"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["SGST"].Value);
                    DRow["IGST"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["IGST"].Value);
                    DRow["GSTPercentage"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);
                    DRow["GSTTaxCode"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["TaxCode"].Value);
                    DRow["CGSTAccCode"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["AccCode1"].Value);
                    DRow["SGSTAccCode"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["AccCode2"].Value);
                    DRow["IGSTAccCode"] = Convert.ToString(GrdDebitNote.Rows[i].Cells["AccCode3"].Value);
                    DRow["HSNNO"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[21].Value);
                    if(chktcs.Checked==true)
                    {
                         DRow["TCSAmount"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[19].Value);
                    }
                   
                    DRow["Description"] = Convert.ToString(GrdDebitNote.Rows[i].Cells[20].Value);
               
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Debit", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["DebitNoteNo"] = Convert.ToString(com);
                    DRow1["ByTo"] = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                    DRow1["AccountCode"] = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    DRow1["AccountName"] = Convert.ToString(GrdAccount.Rows[i].Cells[2].Value);
                    DRow1["Debit"] = Convert.ToString(GrdAccount.Rows[i].Cells[3].Value);
                    DRow1["Credit"] = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                DtAllocate2 = DtCost;

                DataRow DRow2 = null;
                Chki = 0;
                DtData2.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartName", typeof(string))); ;
                DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData2.Columns.Add(new DataColumn("Rate", typeof(double)));
                DtData2.Columns.Add(new DataColumn("NewRate", typeof(double)));
                DtData2.Columns.Add(new DataColumn("DiffRate", typeof(double)));
                DtData2.Columns.Add(new DataColumn("Amount", typeof(double)));
                DtData2.Columns.Add(new DataColumn("TaxPer", typeof(double)));
                DtData2.Columns.Add(new DataColumn("CSGTPer", typeof(double)));
                DtData2.Columns.Add(new DataColumn("CGSTAmt", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
                DtData2.Columns.Add(new DataColumn("SGSTAmt", typeof(double)));
                DtData2.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
                DtData2.Columns.Add(new DataColumn("IGSTAmt", typeof(double)));
                DtData2.Columns.Add(new DataColumn("UGSTPer", typeof(double)));
                DtData2.Columns.Add(new DataColumn("UGSTAmt", typeof(double)));
                DtData2.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("GrnDate", typeof(string)));
                DtData2.Columns.Add(new DataColumn("RectQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SubTotal", typeof(double)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));

                if (GridInvoice.Visible == true)
                {
                    for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                    {
                        DRow2 = DtData2.NewRow();
                        //DRow2["DebitNoteNo"] = Convert.ToString(com);


                        if (StrAction == "Save")
                        {
                            if (CmbType.Text == "Invoice In Order")
                            {
                                if (ChkInnerData1(DtData2, Convert.ToString(GridInvoice[i + 1, 1]), "DtData2") == true)
                                {
                                    com = com;
                                }
                                else
                                {
                                    com = TxtLocationCode.Text + txtCodeGen.Text + Convert.ToString(string.Format("{0:D5}", IntIncNo + Chki)) + FlagG;
                                    Chki++;
                                }
                            }
                            else
                            {
                                com = com;
                            }
                        }
                        else
                        {
                            DRow2["DebitNoteNo"] = com;
                        }

                        DRow2["DebitNoteNo"] = com;
                        DRow2["BillNo"] = Convert.ToString(GridInvoice[i + 1, 1]);
                        DRow2["BillDate"] = Convert.ToString(GridInvoice[i + 1, 2]);
                        DRow2["PartNo"] = Convert.ToString(GridInvoice[i + 1, 3]);
                        DRow2["PartName"] = Convert.ToString(GridInvoice[i + 1, 5]);
                        DRow2["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 6]);
                        DRow2["Rate"] = Convert.ToDouble(GridInvoice[i + 1, 7]);
                        DRow2["NewRate"] = Convert.ToDouble(GridInvoice[i + 1, 8]);

                        DRow2["DiffRate"] = Convert.ToDouble(GridInvoice[i + 1, 9]);
                        DRow2["Amount"] = Convert.ToDouble(GridInvoice[i + 1, 10]);
                        DRow2["TaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 11]);
                        DRow2["CSGTPer"] = Convert.ToDouble(GridInvoice[i + 1, 12]);
                        DRow2["CGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 13]);

                        DRow2["SGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 14]);
                        DRow2["SGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 15]);
                        DRow2["IGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 16]);
                        DRow2["IGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 17]);
                        DRow2["UGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 18]);
                        DRow2["UGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 19]);

                        DRow2["GrnNo"] = Convert.ToString(GridInvoice[i + 1, 20]);
                        DRow2["GrnDate"] = Convert.ToString(GridInvoice[i + 1, 21]);
                        DRow2["RectQty"] = Convert.ToString(GridInvoice[i + 1, 22]);

                        DRow2["SubTotal"] = Convert.ToDouble(GridInvoice[i + 1, 23]);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate3 = DtData2;
                    }
                }


                String Cancel = ""; int FormReceived = 0, EdInclude = 0, EdEligible = 0, SalesEligible = 0, SerEligible = 0, CheckTcs = 0;
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }
                
                if (ChkFormReceived.Checked == true)
                {
                FormReceived = 1;
                }
                else
                {
                FormReceived = 0;
                }
                if (ChkEdIncluded.Checked == true)
                {
                    EdInclude = 1;
                }
                else
                {
                    EdInclude = 0;
                }

                
                if (chkEdEligible.Checked == true)
                {
                    EdEligible = 1;
                }
                else
                {
                    EdEligible = 0;
                }

                if (ChkServiceValue.Checked == true)
                {
                    SerEligible = 1;
                }
                else
                {
                    SerEligible = 0;
                }

                if (chkSaleTaxEligible.Checked == true)
                {
                    SalesEligible = 1;
                }
                else
                {
                    SalesEligible = 0;
                }
                 if (chktcs.Checked == true)
                {
                    CheckTcs = 1;
                }
                else
                {
                    CheckTcs = 0;
                }

                 if (chktcs.Checked == true)
                 {

                     dt = BL.NonAccountsDebitNote(com.ToString(), TxtDebitNoteDate.Text, TxtAccountYear.Text, CmbPartyType.Text, TxtSupplierCode.Text, TxtSupplierName.Text, TxtTotalAmount.Text,
                    TxtAmountInWords.Text, TxtRemarks.Text, "0", SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    DtAllocate, DtAllocate1, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text, txtGoodsValue.Text, txtServiceValue.Text, txtOtherValue.Text,
                    cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text, txtServiceTaxApplicable.Text,
                    cmbtds.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text, txtTdsValue.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtReimbursement.Text,
                    txtServiceTaxAmt.Text, dtDebitDet, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text, txtEdAccName.Text, txtCessAccName.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text,
                    txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, txtCVDPer.Text, txtCVDAmount.Text, txtAdditionalDuty.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text,
                    txtTaxAccCode.Text, txtTaxAccName.Text, CmbSTType.Text, TxtSTPer.Text, TxtSTAmt.Text, FormReceived, TxtFormRecvDt.Text, CmbBillType.Text, EdEligible, SalesEligible, EdInclude, SerEligible, txtTotalValue.Text, DtAllocate2, txtvoucherType.Text
                    , DtAllocate3, TxtInvoiceFrom.Text, TxtInvoiceTo.Text, TxtSItemCode.Text, CmbType.Text, CheckTcs, TxtDebitNoteNo.Text.ToString().Substring(4,4 ), Grandtcstotal.Text, 
                    cmbRef.Text,"0", TxtSubTot.Text
                    );
                 }
                 else if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary"))
                 {
                     if (MdlAuto.CompanyName == "RAMS ENGINEERING INDUSTRIES")
                     {
                         dt = BL.NonAccountsDebitNote(com.ToString(), TxtDebitNoteDate.Text, TxtAccountYear.Text, CmbPartyType.Text, TxtSupplierCode.Text, TxtSupplierName.Text, TxtTotalAmount.Text,
                        TxtAmountInWords.Text, TxtRemarks.Text, TxtDebitNoteNo.Text.ToString().Substring(8, 4), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                        DtAllocate, DtAllocate1, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text, txtGoodsValue.Text, txtServiceValue.Text, txtOtherValue.Text,
                        cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text, txtServiceTaxApplicable.Text,
                        cmbtds.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text, txtTdsValue.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtReimbursement.Text,
                        txtServiceTaxAmt.Text, dtDebitDet, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text, txtEdAccName.Text, txtCessAccName.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text,
                        txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, txtCVDPer.Text, txtCVDAmount.Text, txtAdditionalDuty.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text,
                        txtTaxAccCode.Text, txtTaxAccName.Text, CmbSTType.Text, TxtSTPer.Text, TxtSTAmt.Text, FormReceived, TxtFormRecvDt.Text, CmbBillType.Text, EdEligible, SalesEligible, EdInclude, SerEligible, txtTotalValue.Text, DtAllocate2, txtvoucherType.Text
                        , DtAllocate3, TxtInvoiceFrom.Text, TxtInvoiceTo.Text, TxtSItemCode.Text, CmbType.Text, CheckTcs, "0", "", cmbRef.Text, TxtDebitNoteNo.Text.ToString().Substring(8, 4), TxtSubTot.Text);
                        
                     }
                     else
                     {
  dt = BL.NonAccountsDebitNote(com.ToString(), TxtDebitNoteDate.Text, TxtAccountYear.Text, CmbPartyType.Text, TxtSupplierCode.Text, TxtSupplierName.Text, TxtTotalAmount.Text,
                        TxtAmountInWords.Text, TxtRemarks.Text, TxtDebitNoteNo.Text.ToString().Substring(2, 3), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                        DtAllocate, DtAllocate1, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text, txtGoodsValue.Text, txtServiceValue.Text, txtOtherValue.Text,
                        cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text, txtServiceTaxApplicable.Text,
                        cmbtds.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text, txtTdsValue.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtReimbursement.Text,
                        txtServiceTaxAmt.Text, dtDebitDet, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text, txtEdAccName.Text, txtCessAccName.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text,
                        txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, txtCVDPer.Text, txtCVDAmount.Text, txtAdditionalDuty.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text,
                        txtTaxAccCode.Text, txtTaxAccName.Text, CmbSTType.Text, TxtSTPer.Text, TxtSTAmt.Text, FormReceived, TxtFormRecvDt.Text, CmbBillType.Text, EdEligible, SalesEligible, EdInclude, SerEligible, txtTotalValue.Text, DtAllocate2, txtvoucherType.Text
                        , DtAllocate3, TxtInvoiceFrom.Text, TxtInvoiceTo.Text, TxtSItemCode.Text, CmbType.Text, CheckTcs, "0", "", cmbRef.Text, TxtDebitNoteNo.Text.ToString().Substring(2, 3), TxtSubTot.Text);
                     }
                 }
                 else
                 {
                     dt = BL.NonAccountsDebitNote(com.ToString(), TxtDebitNoteDate.Text, TxtAccountYear.Text, CmbPartyType.Text, TxtSupplierCode.Text, TxtSupplierName.Text, TxtTotalAmount.Text,

                   TxtAmountInWords.Text, TxtRemarks.Text, TxtDebitNoteNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                   DtAllocate, DtAllocate1, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text, txtGoodsValue.Text, txtServiceValue.Text, txtOtherValue.Text,
                   cmbSeriveType.Text, txtTaxableValuePer.Text, txtTaxableValue.Text, txtProviderPer.Text, txtProviderValue.Text, txtRecipientPer.Text, txtRecipientValue.Text, txtServiceTaxApplicable.Text,
                   cmbtds.Text, txtTdsTypeCode.Text, txtTdsTypeName.Text, txtTdsValue.Text, TxtTDSPer.Text, TxtTDSAmt.Text, txtTds30kvalue.Text, txtTdsAdvance.Text, txttransporter.Text, txtMaterial.Text, txtOthers.Text, txtReimbursement.Text,
                   txtServiceTaxAmt.Text, dtDebitDet, txtEDDesCode.Text, txtEdDesName.Text, txtEdAccCode.Text, txtEdAccName.Text, txtCessAccName.Text, txtCessAccName.Text, txtShCessAccCode.Text, txtShCessAccName.Text,
                   txtEdTaxPer.Text, TxtEdAmount.Text, TxtCessPer.Text, TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, txtCVDPer.Text, txtCVDAmount.Text, txtAdditionalDuty.Text, txtTaxDesCode.Text, txttaxDescriptionName.Text,
                   txtTaxAccCode.Text, txtTaxAccName.Text, CmbSTType.Text, TxtSTPer.Text, TxtSTAmt.Text, FormReceived, TxtFormRecvDt.Text, CmbBillType.Text, EdEligible, SalesEligible, EdInclude, SerEligible, txtTotalValue.Text, DtAllocate2, txtvoucherType.Text
                   , DtAllocate3, TxtInvoiceFrom.Text, TxtInvoiceTo.Text, TxtSItemCode.Text, CmbType.Text, CheckTcs, "0", "", cmbRef.Text, "0", TxtSubTot.Text
                   );
                 }


            FlagG = "GDN";
            dt1 = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");
            int j = 0;
            string CreditAccount = "0";
            string DebitAccount = "0";
            string DebitAccountName = "";
            string CreditAccountName = "";
            string salHead = "";
            string Narration = "";
            if (ChkCancel.Checked == false)
            {
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    string ByTo = GrdAccount.Rows[i].Cells[0].Value.ToString();
                    string AccCode = GrdAccount.Rows[i].Cells[1].Value.ToString();
                    string Debit = GrdAccount.Rows[i].Cells[3].Value.ToString();
                    string Credit = GrdAccount.Rows[i].Cells[4].Value.ToString();

                    for (j = 0; j <= GrdAccount.Rows.Count - 1; j++)
                    {
                        if (CreditAccount == "0")
                        {
                            if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "TO")
                            {
                                CreditAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                CreditAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }
                    for (j = 0; j <= GrdAccount.RowCount - 1; j++)
                    {
                        if (DebitAccount == "0")
                        {
                            if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "BY")
                            {
                                DebitAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                DebitAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }



                    string AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    if (i == 0)
                    {
                        salHead = AccountCode;
                    }
                    Narration = TxtRemarks.Text;
                    DataTable dtTrans = new DataTable();

                    if (ByTo == "BY")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtDebitNoteDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GDN", "BY", TxtAccountYear.Text, "", TxtDebitNoteDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtDebitNoteDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GDN", "BY", TxtAccountYear.Text, "", TxtDebitNoteDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }

            #region oldCode Backuo

            //if (ChkCancel.Checked == false)
                //{
                //    for (int i = 0; i < GrdAccount.RowCount - 2; i++)
                //    {

                //        String CreditAccount = "";
                //        for (int j = 0; j <= GrdAccount.Rows.Count - 2; j++)
                //        {
                //            if (GrdAccount.Rows[j].Cells[0].Value.ToString() == "TO")
                //            {
                //                CreditAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                //            }
                //        }
                //        dt = BL.GACTransaction(com.ToString(), TxtDebitNoteDate.Text, Convert.ToString(GrdAccount.Rows[i].Cells[1].Value), CreditAccount, Convert.ToString(GrdAccount.Rows[i].Cells[3].Value), "", "", "", "GDN", Convert.ToString(GrdAccount.Rows[i].Cells[0].Value), TxtAccountYear.Text, "", "", "0", "", "", "0", FlagType, "0");
                //    }
                //}
                //else
                //{
                //    DataTable DeleteDtData = new DataTable();
                //    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GDN", "Delete");
            //}
            #endregion


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno;
                    if (MdlAuto.CompanyName == "RAMS ENGINEERING INDUSTRIES")
                    {
                         voucherno = com;  
                    }
                    else
                    {
                       voucherno  = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text);
                    }
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    if (chktcs.Checked == true)
                    {
                        if (cmbRef.Text == "New Ref")
                        {
                            if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                FrmRptView Report1 = new FrmRptView("Reports//DebitNoteTCS.rpt", ("({tbl_debitnoteht.DebitNoteNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                                Report1.Show();
                            }
                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                FrmRptView Report1 = new FrmRptView("Reports//debiltNoteSumtcs.rpt", ("({viwDebitnoteTcs.DebitNoteNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                                Report1.Show();
                            }
                        }
                    }
                    else if ((chktcs.Checked == false) && (CmbType.Text == "Supplementry"))
                    {
                        if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            FrmRptView Report1 = new FrmRptView("Reports//debitNoteSuppTCS.rpt", ("({Tbl_DebitNoteHt.DebitNoteNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report1.Show();
                        }
                    }

                    else
                    {
                        if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            FrmRptView Report1 = new FrmRptView("Reports//debiltNote.rpt", ("({Tbl_DebitNoteHt.DebitNoteNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report1.Show();
                        }
                    }
                    if (StrAction == "Save")
                    {
                        string strInsert = string.Empty;
                        string strInvoice = string.Empty;
                        string strIrnno = string.Empty;
                        //strInsert = "Insert";

                        strInsert = "GenDebitNoteIRN";

                        // strInsert = @"""Insert""";


                        strInvoice = voucherno.ToString();


                        FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));


                        //string str = "\"" + strInsert + "\"" + " " + "\"" + strInvoice + "\"" +"\"" + " ";

                        string str = "\"" + strInsert + "\"" + " " + "\"" + strInvoice + "\"" + " " + "\"" + strIrnno + "\"";

                        //System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);

                        //string str = strInsert.ToString() + " " + com.ToString();

                        //ExecCommand(config_file.ToString(), str);

                        //System.Diagnostics.ProcessStartInfo Process = new System.Diagnostics.ProcessStartInfo();
                        //Process.FileName = config_file.ToString();
                        //Process.Arguments = str;
                        //Process.WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden; //Hides GUI
                        //Process.CreateNoWindow = true; //Hides console

                        System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);


                        //FileInfo config_file = new FileInfo(String.Format("{0}\\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace(@"CymtecWebAPI\bin\Release", "")));

                        // System.Diagnostics.Process.Start(@"D:/Kohi_Akka_FinalSource/IsmartCymtec_WebApi/IsmartCymtecWebApi/IsmartCymtecWebApi/bin/Debug/IsmartCymtecWebApi.exe", null, null, null);
                        //System.pr "C:\Users\kohila\Desktop\Prema_17-10-2020\WEbAPIConsoleTest\Test\Test\bin\Debug\Test.exe";
                    }
                    GrdDebitNote.Rows.Clear();
                    GrdAccount.Rows.Clear();
                   // GridInvoice.Rows.Count = 1;
                    DtData2.Rows.Clear();
                    GrdPndDebitNote.Rows.Clear();
                    DtCost.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    ClearData();
                    DTP1.Enabled = true;
                    TxtSupplierCode.Enabled = true;
                    txtvoucherType.Text = "General";

                    
                    SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                   SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtSupplierCode.Focus();
                    TxtSubTot.Clear();
                    label41.Visible = false;
                    TxtFromInvNo.Visible = false;
                    label44.Visible = false;
                    TxtToInvNo.Visible = false;
                    LblRate.Visible = false;
                    TxtNewRate.Visible = false;
                    LblPercentage.Visible = false;
                    TxtDbtTax.Visible = false;
                    TxttaxCode.Visible = false;
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GDN";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtDebitNoteNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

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
                Digit();
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }                                 
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {

                    if (SW.ChkRepeatData("Tbl_DebitNoteht", "DebitNoteNo", TxtDebitNoteNo.Text + "/" + TxtAccountYear.Text))
                    {
                        //if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                        //if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                        //if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                        //{
                        //    MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                        //    return;
                        //}

                    }

                    if (InnerGridChk() == false)
                    {
                        return;
                    }
                    
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction); 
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdDebitNote.Rows.Clear();
                    GridInvoice.Rows.Count = 1;
               
                    //DtData2.Rows.Clear();
                    GrdPndDebitNote.Rows.Clear();
                    GrpINvoice.Visible = false;
                    ClearData();
                    GrdAccount.Rows.Clear();
                    label36.Visible = false;
                    TxtInvoiceFrom.Visible = false;
                    DTPINV.Visible = false;
                    label25.Visible = false;
                    label35.Visible = false;
                    TxtInvoiceTo.Visible = false;
                    DTPINTO.Visible = false;
                    label38.Visible = false;
                    TxtSItemCode.Visible = false;
                    label39.Visible = false;
                    BtnProcess.Visible = false;
                    StrAction = "Save";
                    DTP1.Enabled = true;
                    TxtSupplierCode.Enabled = true;
                    DtCost.Rows.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();                    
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Party":
                        if (CmbPartyType.Text == "Customer")
                        {
                            //SW.SWComSearch("Select distinct b.CustomerCode ,a.CustomerName,a.Branch  from Tbl_CustomerHt a, Tbl_InvoiceHd1 b,Tbl_InvoiceDt1 c where a.CustomerCode=b.CustomerCode and b.InvoiceNo=c.InvoiceNo and b.InvoiceDate Between  Convert(datetime,'" + TxtInvoiceFrom.Text + "',103) and Convert(datetime,'" + TxtInvoiceTo.Text + "',103) ", "Party", "b.CustomerCode", "a.CustomerName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("Select distinct b.CustomerCode ,a.CustomerName,a.Branch  from Tbl_CustomerHt a, Tbl_InvoiceHd1 b,Tbl_InvoiceDt1 c where a.CustomerCode=b.CustomerCode and b.InvoiceNo=c.InvoiceNo", "Party", "b.CustomerCode", "a.CustomerName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select AccCode,AccName  from Tbl_Account  where MainGroup not in('INDIRECT EXPENSES','DIRECT EXPENSES') and isnull(inactivestatus,0)=0 and AccYear='" + MdlAuto.StrAccYear + "' ", "Party", "AccCode", "AccName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        //if (CmbPartyType.Text == "Subcontractor")
                        //{
                        //    SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd where PartyType='Subcontractor'", "Party", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;
                    //case "Debit":
                    //    SW.SWComSearch("select distinct DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName,TotalAmount from Tbl_DebitNoteHt where AccountYear='" + MdlAuto.StrAccYear + "'", "Debit", "DebitNoteNo", "DebitNoteDate", this, "where", "Debit Note No", "Debit Note Date", "Desc", "SupplierCode", "Supplier Code", "Suppliername", "Supplier Name", "TotalAmount", "Total Amount", "", "", "", "", "", 0, "");
                    //    break;

                    case "ToAccount":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and isnull(inactivestatus,0)=0 ", "ToAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Bill":
                        if (CmbPartyType.Text == "Customer")
                        {
                            //SW.SWComSearch("select distinct a.InvoiceNo,a.InvoiceDate,b.Amount from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b  WHERE A.InvoiceNo=b.InvoiceNo  and  a.CustomerCode='" + TxtSupplierCode.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "'", "Bill", " a.InvoiceNo", "a.InvoiceDate", this, "where", "Bill No", "Bill Date", "Asc", "b.Amount", "Bill Amount", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select distinct a.InvoiceNo,a.InvoiceDate,b.Qty,b.Rate,b.Amount,b.GstPer from Tbl_InvoiceHd1 a,Tbl_InvoiceDt1 b  WHERE A.InvoiceNo=b.InvoiceNo  and  a.CustomerCode='" + TxtSupplierCode.Text + "'", "Bill", " a.InvoiceNo", "a.InvoiceDate", this, "where", "Bill No", "Bill Date", "Asc", "b.Qty", "Qty", "b.Rate", "Rate", "b.Amount", "Amount", "b.GstPer", "Gst Percentage", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct BillNo,BillDate,BillAmount,BalAmt,VoucherNo from ViwBillDetailsWithAccYear  WHERE BalAmt>0 and  partyCode='" + TxtSupplierCode.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'", "Bill", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Asc", "BillAmount", "Bill Amount", "BalAmt", "Amount", "VoucherNo", "Voucher No", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Invoice":
                        DataTable DS = new DataTable();
                        DS = BL.SettingData("fill", "", "", "", "", "", "", "");
                        int row = DS.Rows.Count;
                        if (row > 0)
                        {
                            if (Convert.ToString(DS.Rows[0]["HundiGrnApplicaple"]) == "No")
                            {
                                SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and b.CustomerCode='" + TxtSupplierCode.Text + "' and a.PartCode='" + TxtSItemCode.Text + "'", "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate	from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c,Tbl_HundiHt e,Tbl_HundiDt f where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and e.Sino=f.Sino and a.InvoiceNo=f.InvoiceNo and b.CustomerCode='" + TxtSupplierCode.Text + "' and a.PartCode='" + TxtSItemCode.Text + "'", "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate	from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c,Tbl_HundiHt e,Tbl_HundiDt f where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and e.Sino=f.Sino and a.InvoiceNo=f.InvoiceNo and b.CustomerCode='" + TxtSupplierCode.Text + "' and a.PartCode='" + TxtSItemCode.Text + "'", "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "TDSType":
                        SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ItemCode":
                        SW.SWComSearch("select distinct b.itemCode,b.ItemName,b.CustomerPartNo from Tbl_CustItemDt as a,Tbl_ItemHD as b where a.itemcode=b.itemcode and a.customercode='"+ TxtSupplierCode.Text +"'", "ItemCode", "b.itemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PndPartyCode":
                        string str = "select distinct a.PartyCode,a.PartyName from (select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";

                        if (TxtPndBillNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.BillNo=" + "'" + TxtPndBillNo.Text + "'";
                        }
                        if (TxtPndGRNNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.GrnNo=" + "'" + TxtPndGRNNo.Text + "'";
                        }

                        SW.SWComSearch(str, "PndPartyCode", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PndGrnNo":
                        string str1 = "select distinct a.GrnNo,a.GrnDate from (select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.scGrnDate as GrnDate,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";
                        if (TxtPndPartyName.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.PartyCode=" + "'" + TxtPndPartyCode.Text + "'";
                        }
                        if (TxtPndBillNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtPndBillNo.Text + "'";
                        }

                        SW.SWComSearch(str1, "PndGrnNo", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PndBillNo":
                        string str2 = "select distinct a.BillNo,a.BillDate from (select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.ReceivedQty>b.ReceivedQty union select e.VoucherNo,a.SCGrnNo as GrnNo,a.scGrnDate as GrnDate,a.SubContCode as PartyCode,a.SubContName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.RecQuantity,d.ReceivedQty as AdvQty,d.Rate,0 as RateDiff from Tbl_SCGrnHd a,Tbl_SCGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.SCGrnNo=b.SCGrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.SCGrnNo=c.GrnNo and b.RetItemCode=d.MaterialCode and d.ReceivedQty>b.RecQuantity union select e.VoucherNo,a.GrnNo as GrnNo,a.GrnDate as GrnDate,a.SupplierCode as PartyCode,a.SupplierName as PartyName,e.BillNo,e.BillDate,e.BillAmount,b.ReceivedQty,d.ReceivedQty as AdvQty,d.Rate,d.RateDiff from Tbl_SupGrnHd a,Tbl_SupGrnDt b,Tbl_PurchaseBillGrnDt c,Tbl_PurchaseBillItemsDt d,Tbl_PurchaseBillHd e where e.VoucherNo not in(select VoucherNo from Tbl_DebitNoteDt where VoucherNo=e.VoucherNo) and c.VoucherNo=e.VoucherNo and a.GrnNo=b.GrnNo and c.VoucherNo=d.VoucherNo and a.AccYear='" + SW.AccountYear() + "' and a.GrnNo=c.GrnNo and b.ItemCode=d.MaterialCode and d.RateDiff>0)a where (1=1) ";
                        if (TxtPndPartyName.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.PartyCode=" + "'" + TxtPndPartyCode.Text + "'";
                        }
                        if (TxtPndGRNNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.GrnNo=" + "'" + TxtPndGRNNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "PndBillNo", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocationCode":
                        string Sstr = "select distinct a.LocationCode,c.LocationName from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b,Tbl_Location c where a.DebitNoteNo=b.DebitNoteNo and a.LocationCode=c.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.DebitNoteDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        if (TxtSDebitNoteNo.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "a.DebitNoteNo=" + "'" + TxtSDebitNoteNo.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "b.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }
                        if (TxtSPartyName.Text != "Press F1 For Help")
                        {
                            Sstr = Sstr + "and" + " " + "a.SupplierCode=" + "'" + TxtSPartyCode.Text + "'";
                        }


                        SW.SWComSearch(Sstr, "SLocationCode", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SBillNo":
                        string Sstr1 = "select distinct b.BillNo,b.BillDate from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b,Tbl_Location c where a.DebitNoteNo=b.DebitNoteNo and a.LocationCode=c.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.DebitNoteDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        if (TxtSDebitNoteNo.Text != "Press F1 For Help")
                        {
                            Sstr1 = Sstr1 + "and" + " " + "a.DebitNoteNo=" + "'" + TxtSDebitNoteNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            Sstr1 = Sstr1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSPartyName.Text != "Press F1 For Help")
                        {
                            Sstr1 = Sstr1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSPartyCode.Text + "'";
                        }

                        SW.SWComSearch(Sstr1, "SBillNo", "b.BillNo", "b.BillDate", this, "where", "Bill No", "Bill Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SPartyCode":
                        string Sstr2 = "select distinct a.SupplierCode,a.SupplierName from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b,Tbl_Location c where a.DebitNoteNo=b.DebitNoteNo and a.LocationCode=c.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.DebitNoteDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        if (TxtSDebitNoteNo.Text != "Press F1 For Help")
                        {
                            Sstr2 = Sstr2 + "and" + " " + "a.DebitNoteNo=" + "'" + TxtSDebitNoteNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            Sstr2 = Sstr2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            Sstr2 = Sstr2 + "and" + " " + "b.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(Sstr2, "SPartyCode", "a.SupplierCode", "a.SupplierName", this, "where", "Party Code", "Party Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Debit":
                        string Sstr3 = "select distinct a.DebitNoteNo,a.DebitNoteDate from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b,Tbl_Location c where a.DebitNoteNo=b.DebitNoteNo and a.LocationCode=c.LocationCode and a.AccountYear='" + SW.AccountYear() + "' and a.DebitNoteDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        if (TxtSPartyName.Text != "Press F1 For Help")
                        {
                            Sstr3 = Sstr3 + "and" + " " + "a.SupplierCode=" + "'" + TxtSPartyCode.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            Sstr3 = Sstr3 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                        if (TxtSBillNo.Text != "Press F1 For Help")
                        {
                            Sstr3 = Sstr3 + "and" + " " + "b.BillNo=" + "'" + TxtSBillNo.Text + "'";
                        }

                        SW.SWComSearch(Sstr3, "Debit", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "ExciseTax":
                        SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0002' and Purchase=1", "ExciseTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SalesTax":
                        SW.SWComSearch("select distinct TaxCode,Description from Tbl_TaxMaster where TaxGroupCode='T0001'and Purchase=1", "SalesTax", "TaxCode", "Description", this, "where", "Tax Code", "Tax Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "GSTTax":
                        SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 ", "GSTTax", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "TCStax":
                        SW.SWComSearch("select distinct TaxCode,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='TCS'", "TCStax", "TaxCode", "PerCentage", this, "Where", "Tax Code", "Tax PerCentage", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "HSNNO":
                        SW.SWComSearch("select TariffCode ,TariffName from Tbl_Tariff where  1=1", "HSNNO", "TariffName", "", this, "Where", "Tariff Code", "Tariff Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "GSTTax1":
                        SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where  Purchase=1 and TaxGroupName='GST'", "GSTTax1", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "InvoiceNew":
                        if (TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and b.CustomerCode='" + TxtSupplierCode.Text + "' and a.PartCode='" + TxtSItemCode.Text + "'", "InvoiceNew", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and b.CustomerCode='" + TxtSupplierCode.Text + "' ", "InvoiceNew", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "InvoiceNew1":
                        if (TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and b.CustomerCode='" + TxtSupplierCode.Text + "' and a.PartCode='" + TxtSItemCode.Text + "'", "InvoiceNew1", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 a,Tbl_InvoiceHd1 b,Tbl_itemhd c where a.InvoiceNo=b.InvoiceNo and a.PartCode=c.ItemCode and b.CustomerCode='" + TxtSupplierCode.Text + "' ", "InvoiceNew1", "b.InvoiceNo", "b.InvoiceDate", this, "Where", "Bill No", "Bill Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "Party":
                        TxtSupplierCode.Text = FrmView.listvar;
                        TxtSupplierName.Text = FrmView.ListSubVar;
                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State1", "ViwAllvendors", "CustomerCode", TxtSupplierCode.Text);
                        }
                        // dt.Rows.Clear();
                        // dt = BL.SelectCreditNote(TxtSupplierCode.Text, "InvoiceBal", "", "", "","","");
                        ////dt = BL.SelectBankReceipts("", "InvoiceBal", "", "", "",TxtCustomerCode.Text, "");
                        //if (dt.Rows.Count > 0)
                        //{
                        //    for (int i = 0; i < dt.Rows.Count; i++)
                        //    {
                        //        GrdDebitNote.Rows.Add();
                        //        GrdDebitNote.Rows[i].Cells[0].Value = "Against Ref.";
                        //        GrdDebitNote.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                        //        GrdDebitNote.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        //        GrdDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                        //        GrdDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                        //        GrdDebitNote.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                        //        GrdDebitNote.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                        //    }
                        //}
                        GrdAccount.Rows.Clear();
                        GrdAccount.Rows.Add();
                        GrdDebitNote.Rows.Clear();
                        dtDebitDet.Rows.Clear();
                         //GridInvoice.Rows.Count = 1;
                       // GridInvoice.Rows.Count = 2;
                        TxtSItemCode.Clear();
                        GrdAccount.Rows[0].Cells[0].Value = "BY";
                        GrdAccount.Rows[0].Cells[1].Value = TxtSupplierCode.Text;
                        GrdAccount.Rows[0].Cells[2].Value = TxtSupplierName.Text;
                        GrdAccount.Rows[0].Cells[3].Value = "0.00";
                        GrdAccount.Rows[0].Cells[4].Value =TxtTotalAmount.Text;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State1", "ViwAllvendors", "CustomerCode", TxtSupplierCode.Text);
                        }
                        StateCode = SW.SWGet_Name("StateCode", "TBl_Location", "LocationCode", TxtLocationCode.Text);
                        break;
                    case "Debit":
                        TxtSDebitNoteNo.Text = FrmView.listvar;
                        break;
                    case "Invoice":
                        DataTable dt = new DataTable();
                        GridInvoice.Rows.Count = 1;
                        dt = BL.SelectNonAccDebitNote(FrmView.listvar, "BtnInvoiceProcess", "", TxtInvoiceFrom.Text, TxtInvoiceTo.Text, "", TxtSupplierCode.Text, TxtSItemCode.Text);
                        if (dt.Rows.Count > 0)
                        {
                            GridInvoice.Rows.Add();
                            GridInvoice[GridInvoice.Rows.Count - 1, 1] = dt.Rows[0]["InvoiceNo"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 2] = Convert.ToDateTime(dt.Rows[0]["InvoiceDate"]).ToString("dd/MM/yyyy");
                            GridInvoice[GridInvoice.Rows.Count - 1, 3] = dt.Rows[0]["PartCode"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 4] = dt.Rows[0]["CustomerPartNo"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 5] = dt.Rows[0]["PartName"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 6] = dt.Rows[0]["Qty"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 7] = dt.Rows[0]["Rate"].ToString();
                            //GridInvoicGridInvoice.Rows.Count-1 1, 8] = dt.Rows[i]["PartName"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 10] = dt.Rows[0]["Amount"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 11] = dt.Rows[0]["GstPer"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 12] = dt.Rows[0]["EDPer"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 13] = dt.Rows[0]["EDAmt"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 14] = dt.Rows[0]["TaxPer"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 15] = dt.Rows[0]["TaxAmt"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 16] = dt.Rows[0]["SerTaxPer"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 17] = dt.Rows[0]["SerTaxAmt"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 18] = dt.Rows[0]["SBCessPer"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 19] = dt.Rows[0]["SBCessAmount"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 20] = dt.Rows[0]["GrnNo"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 21] = dt.Rows[0]["GrnDate"].ToString();
                            GridInvoice[GridInvoice.Rows.Count - 1, 22] = dt.Rows[0]["RectQty"].ToString();
                        }
                        else
                        {
                            GridInvoice.Rows.Count = 2;
                        }
                        SW.SWRowHeaderNocomp(GridInvoice);


                        break;
                    case "Bill":
                        int RowCount = GrdDebitNote.RowCount;
                        if (CmbPartyType.Text == "Customer")
                        {

                            
                            if ((GrdDebitNote.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdDebitNote, FrmView.listvar, 0))
                                {
                                    RowCount = GrdDebitNote.RowCount;
                                    GrdDebitNote.Rows.Add();
                                    GrdDebitNote.Rows[RowCount - 1].Cells[0].Value = "Against Ref.";
                                    GrdDebitNote.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdDebitNote.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[5].Value = true;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[6].Selected = true;
                                    // GrdDebitNote.CurrentCell = GrdDebitNote.Rows[RowCount - 1].Cells[5];
                                    GrdDebitNote.Rows[RowCount - 1].Cells[8].Value = "Credit";
                                    GrdDebitNote.Rows[RowCount - 1].Cells[9].Value = FrmView.listvar;

                                   
                                }
                                else
                                {
                                    MessageBox.Show("Bill No Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdDebitNote, FrmView.listvar, 0))
                                {
                                    //RowCount = GrdDebitNote.RowCount;
                                    //GrdDebitNote.CurrentRow.Cells[0].Value = "Against Ref.";
                                    //GrdDebitNote.CurrentRow.Cells[1].Value = FrmView.listvar;
                                    //GrdDebitNote.CurrentRow.Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    //GrdDebitNote.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                    //GrdDebitNote.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                    //GrdDebitNote.CurrentRow.Cells[5].Value = true;
                                    //GrdDebitNote.CurrentRow.Cells[6].Selected = true;
                                    ////  GrdDebitNote.CurrentCell = GrdDebitNote.CurrentRow.Cells[5];
                                    //GrdDebitNote.CurrentRow.Cells[8].Value = "Credit";
                                    //GrdDebitNote.CurrentRow.Cells[9].Value = FrmView.listvar;

                                    RowCount = GrdDebitNote.RowCount;
                                    GrdDebitNote.CurrentRow.Cells[0].Value = "Against Ref.";
                                    GrdDebitNote.CurrentRow.Cells[1].Value = FrmView.listvar;
                                    GrdDebitNote.CurrentRow.Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdDebitNote.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDebitNote.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                    GrdDebitNote.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                                    GrdDebitNote.CurrentRow.Cells[6].Selected = true;
                                   // GrdDebitNote.CurrentCell = GrdDebitNote.CurrentRow.Cells[5];
                                    GrdDebitNote.CurrentRow.Cells[8].Value = "Credit";
                                    GrdDebitNote.CurrentRow.Cells[9].Value = FrmView.listvar;
                                    GrdDebitNote.CurrentRow.Cells["GstPercentage"].Value = FrmView.ListSubVar4;
                                }
                                else
                                {
                                    MessageBox.Show("Bill No Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        else
                        {


                           // int RowCount = GrdDebitNote.RowCount;
                            if ((GrdDebitNote.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdDebitNote, FrmView.listvar, 0))
                                {
                                    RowCount = GrdDebitNote.RowCount;
                                    GrdDebitNote.Rows.Add();
                                    GrdDebitNote.Rows[RowCount - 1].Cells[0].Value = "Against Ref.";
                                    GrdDebitNote.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdDebitNote.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[5].Value = true;
                                    GrdDebitNote.Rows[RowCount - 1].Cells[6].Selected = true;
                                    // GrdDebitNote.CurrentCell = GrdDebitNote.Rows[RowCount - 1].Cells[5];
                                    GrdDebitNote.Rows[RowCount - 1].Cells[8].Value = "Credit";
                                    GrdDebitNote.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar3;
                                }
                                else
                                {
                                    MessageBox.Show("Bill No Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdDebitNote, FrmView.listvar, 0))
                                {
                                    RowCount = GrdDebitNote.RowCount;
                                    GrdDebitNote.CurrentRow.Cells[0].Value = "Against Ref.";
                                    GrdDebitNote.CurrentRow.Cells[1].Value = FrmView.listvar;
                                    GrdDebitNote.CurrentRow.Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdDebitNote.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDebitNote.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                    GrdDebitNote.CurrentRow.Cells[5].Value = true;
                                    GrdDebitNote.CurrentRow.Cells[6].Selected = true;
                                    //  GrdDebitNote.CurrentCell = GrdDebitNote.CurrentRow.Cells[5];
                                    GrdDebitNote.CurrentRow.Cells[8].Value = "Credit";
                                    GrdDebitNote.CurrentRow.Cells[9].Value = FrmView.ListSubVar3;
                                }
                                else
                                {
                                    MessageBox.Show("Bill No Already Exists", SW.strCompanyName);
                                }
                            }
                        }


                        break;

                    case "GSTTax":

                        int RowCountG = GrdDebitNote.RowCount;
                        if ((GrdDebitNote.CurrentCell.RowIndex + 1) == RowCountG)
                        {
                            GrdDebitNote.Rows[RowCountG - 1].Cells["TaxCode"].Value = FrmView.listvar;
                            GrdDebitNote.Rows[RowCountG - 1].Cells["GstPercentage"].Value = FrmView.ListSubVar1;
                            GrdDebitNote.Rows[RowCountG - 1].Cells["AccCode1"].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                            GrdDebitNote.Rows[RowCountG - 1].Cells["AccCode2"].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                            GrdDebitNote.Rows[RowCountG - 1].Cells["AccCode3"].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);                            
                        }
                        else
                        {
                            GrdDebitNote.CurrentRow.Cells["TaxCode"].Value = FrmView.listvar;
                            GrdDebitNote.CurrentRow.Cells["GstPercentage"].Value = FrmView.ListSubVar1;
                            GrdDebitNote.CurrentRow.Cells["AccCode1"].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                            GrdDebitNote.CurrentRow.Cells["AccCode2"].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                            GrdDebitNote.CurrentRow.Cells["AccCode3"].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", FrmView.listvar);
                        } 
                        break;
                    case "TCStax":
                        int RowCountT = GrdDebitNote.RowCount;
                        if ((GrdDebitNote.CurrentCell.RowIndex + 1) == RowCountT)
                        {
                            //GrdDebitNote.Rows[RowCountT - 1].Cells["TaxCode"].Value = FrmView.listvar;
                            GrdDebitNote.Rows[RowCountT - 1].Cells["GstPercentage"].Value = FrmView.ListSubVar;
                        
                        }
                        else
                        {
                            //GrdDebitNote.CurrentRow.Cells["TaxCode"].Value = FrmView.listvar;
                            GrdDebitNote.CurrentRow.Cells["GstPercentage"].Value = FrmView.ListSubVar;
                         
                        }
                        break;

                    case "HSNNO":
                        GrdDebitNote.CurrentRow.Cells["HSNNo"].Value = FrmView.listvar;
                        break;
                    case "GSTTax1":


                        TxtDbtTax.Text = FrmView.ListSubVar1;
                        TxttaxCode.Text = FrmView.listvar;
                        int RowCountNew = GrdDebitNote.RowCount;
                        if (RowCountNew > 0)
                        {
                            for (int i = 0; i < RowCountNew - 1; i++)
                            {
                                GrdDebitNote.Rows[i].Cells["TaxCode"].Value = TxttaxCode.Text;
                                GrdDebitNote.Rows[i].Cells["GstPercentage"].Value = TxtDbtTax.Text;
                                GrdDebitNote.Rows[i].Cells["AccCode1"].Value = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", TxttaxCode.Text);
                                GrdDebitNote.Rows[i].Cells["AccCode2"].Value = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", TxttaxCode.Text);
                                GrdDebitNote.Rows[i].Cells["AccCode3"].Value = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", TxttaxCode.Text);
                            }
                        }
                        break;

                    case "TDSType":
                        txtTdsTypeCode.Text = FrmView.listvar;
                        txtTdsTypeName.Text = FrmView.ListSubVar;
                        txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text)).ToString();
                        Digit();
                        if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                        }
                        if (Convert.ToDouble(txttransporter.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txttransporter.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtMaterial.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtMaterial.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtOthers.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtOthers.Text)).ToString();
                        }
                        dt = BL.SelectExpenseJournal(TxtSupplierCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {

                            if (dt.Rows[0]["Company"].ToString() != "")
                            {
                                if (dt.Rows[0]["Company"].ToString() == "Company")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                        //txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        //txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Firm")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {

                                        TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                        //txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        //txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Individual")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                        //txtTdsAccCode.Text = dt1.Rows[0]["Account"].ToString();
                                        //txtTdsAccName.Text = SW.SWGet_Name("AccName", "tbl_account", "AccCode", dt1.Rows[0]["Account"].ToString());

                                    }

                                }
                            }

                        }
                        //TxtTDSPer.Text = "2";

                        break;

                    case "ItemCode":
                        //int RowCount1 = GridInvoice.RowSel;
                        TxtSItemCode.Text = FrmView.listvar;
                        GrdDebitNote.Rows.Clear();
                        GridInvoice.Rows.Count = 1;
                        GridInvoice.Rows.Count = 2;
                        //// RowCount = GridInvoice.Rows.Count;
                        //GridInvoice[RowCount1, 1] = FrmView.listvar;
                        //GridInvoice[RowCount1, 2] = FrmView.ListSubVar;
                        //GridInvoice[RowCount1, 3] = FrmView.ListSubVar1;
                        //GridInvoice[RowCount1, 5] = FrmView.ListSubVar2;
                        //GridInvoice[RowCount1, 6] = FrmView.ListSubVar3;

                        break;

                    case "ToAccount":
                        RowCount = GrdAccount.RowCount;
                        if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 1))
                            {
                                RowCount = GrdAccount.RowCount;
                                GrdAccount.Rows.Add();
                                GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdAccount.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdAccount.Rows[RowCount - 1].Cells[4].Selected = true;
                                GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 1))
                            {
                                RowCount = GrdAccount.RowCount;
                                GrdAccount.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdAccount.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdAccount.CurrentRow.Cells[4].Selected = true;
                                GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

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
                        txtSLocationCode.Text = FrmView.listvar;
                        txtSLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "SBillNo":
                        TxtSBillNo.Text = FrmView.listvar;
                       
                        break;
                    case "SPartyCode":
                        TxtSPartyCode.Text = FrmView.listvar;
                        TxtSPartyName.Text = FrmView.ListSubVar;
                        break;



                    case "ExciseTax":
                        txtEDDesCode.Text = FrmView.listvar;
                        txtEdDesName.Text = FrmView.ListSubVar;
                        dt = BL.SelectPurDetails(txtEDDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (FrmView.listvar == "P00014")
                            {
                                txtCVDPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                            }
                            else
                            {
                                if (dt.Rows[0]["SPercentage1"].ToString() != "")
                                {
                                    txtEdTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                    txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                                    txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                                }
                                if (dt.Rows[0]["SPercentage2"].ToString() != "")
                                {
                                    TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                                    txtCessAccCode.Text = dt.Rows[0]["AccCode2"].ToString();
                                    txtCessAccName.Text = dt.Rows[0]["SDescription2"].ToString();
                                }
                                if (dt.Rows[0]["SPercentage3"].ToString() != "")
                                {
                                    TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                                    txtShCessAccCode.Text = dt.Rows[0]["AccCode3"].ToString();
                                    txtShCessAccName.Text = dt.Rows[0]["SDescription3"].ToString();
                                }
                            }
                            CalculateNetTotal();
                        }

                        break;
                    case "SalesTax":
                        txtTaxDesCode.Text = FrmView.listvar;
                        txttaxDescriptionName.Text = FrmView.ListSubVar;
                        dt = BL.SelectPurDetails(txtTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            if (dt.Rows[0]["SPercentage1"].ToString() != "")
                            {
                                TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                                txtTaxAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                                txtTaxAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                            }
                            CalculateNetTotal();
                        }
                        break;

                    case "InvoiceNew":
                        TxtFromInvNo.Text = FrmView.listvar;
                        break;

                    case "InvoiceNew1":
                        TxtToInvNo.Text = FrmView.listvar;
                        FillDtTable();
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

        private void FrmCreditNote_Load(object sender, EventArgs e)
        {
            DateTime a;
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSDebitNote);
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdDebitNote);
                SW.SWRowHeaderNo(GrdSDebitNote);
                SW.SWRowHeaderNo(GrdAccount);
                SW.SWRowHeaderNo(GrdDebitNote);

                SW.SWRowHeaderNo(GrdCostCenter);
                SW.SWRowHeaderNo(GrdCostCenter);
                SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                cmbSeriveType.Items.Clear();
                PnlCostCenter.Height = 210;
                dt = BL.SelectExpenseJournal("", "ServiceTax", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    cmbSeriveType.Items.Add("");
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        cmbSeriveType.Items.Add(dt.Rows[i][0].ToString());
                    }
                }
                TxtSupplierCode.Enabled = true;
                DTP1.Enabled = true;
                txtvoucherType.Text = "General";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (TxtSupplierCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "ViwAllvendors", "CustomerCode", TxtSupplierCode.Text);
                }
                StateCode = SW.SWGet_Name("StateCode", "TBl_Location", "LocationCode", TxtLocationCode.Text);
                TxtInvoiceFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                TxtInvoiceTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                //FillGrid("");
                Digit();
                DTP3.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                a = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
               // DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP4.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
               // DTP4.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);

               
                dtDebitDet.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("PartyCode", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("PartyName", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("BillNo", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("BillDate", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AdvisedQty", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("DiffQty", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("Rate", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("RateDiff", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("DebitAmt", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("ChkSelect", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("SlNo", typeof(int)));
                dtDebitDet.Columns.Add(new DataColumn("GRNNo", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("PONo", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AccRate", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AccValue", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("GSTPercentage", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("TaxCode", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AccCode1", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AccCode2", typeof(string)));
                dtDebitDet.Columns.Add(new DataColumn("AccCode3", typeof(string)));

                DtCost.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
                DtCost.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("CostCenterCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("CostCenterName", typeof(string)));
                DtCost.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtCost.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCost.Columns.Add(new DataColumn("SlNo", typeof(int)));


                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));

                CheckDate(SW.SWDateNow().ToString("dd/MM/yyyy"));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Digit()
        {

            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (txtTotalValue.Text == "") txtTotalValue.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
            if (txtReimbursement.Text == "") txtReimbursement.Text = "0.00";
            if (txtOtherValue.Text == "") txtOtherValue.Text = "0.00";
            if (txtGoodsValue.Text == "") txtGoodsValue.Text = "0.00";
            if (txtServiceValue.Text == "") txtServiceValue.Text = "0.00";
            if (txtServiceTaxAmt.Text == "") txtServiceTaxAmt.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";
            if (TxtTotalAmount.Text == "") TxtTotalAmount.Text = "0.00";
            if (txtCVDPer.Text == "") txtCVDPer.Text = "0.00";
            if (txtCVDAmount.Text == "") txtCVDAmount.Text = "0.00";
            if (txtAdditionalDuty.Text == "") txtAdditionalDuty.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";

            if (txtEdTaxPer.Text == "") txtEdTaxPer.Text = "0.00";
            if (TxtEdAmount.Text == "") TxtEdAmount.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (txtTotalValue.Text == "") txtTotalValue.Text = "0.00";
            if (TxtSubTot.Text == "") TxtSubTot.Text = "0.00";
            if (Grandtcstotal.Text == "") Grandtcstotal.Text = "0.00";
     

        }

        private void FrmCreditNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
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
                BtnCancel_Click("Cancel", e);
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

        private void FrmCreditNote_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdSDebitNote_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        public void DisplayHeaderTable(string DebitNoteNo, String Type)
        {
            try
            {
                DataTable DtDisp = new DataTable();
                //string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                DtDisp = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectHd", "", "", "", "", "", "");
                if (DtDisp.Rows.Count > 0)
                {
                    txtCodeGen.Text = DtDisp.Rows[0]["Codegen"].ToString();
                    TxtLocationCode.Text = DtDisp.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                     CmbType.Text = DtDisp.Rows[0]["Type"].ToString();
                    if (MdlAuto.CompanyName =="RAMS ENGINEERING INDUSTRIES") 
                    {
                        if  (CmbType.Text=="Supplementary" )
                        {
                            TxtDebitNoteNo.Text = DebitNoteNo.ToString();
                        }
                        else
                        {
TxtDebitNoteNo.Text = DebitNoteNo.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        }
                    }
                    else
                    {
 TxtDebitNoteNo.Text = DebitNoteNo.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                    }
                   
                    TxtDebitNoteDate.Text = Convert.ToDateTime(DtDisp.Rows[0]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                    CmbPartyType.Text = DtDisp.Rows[0]["PartyType"].ToString();
                    TxtAccountYear.Text = DtDisp.Rows[0]["AccountYear"].ToString();
                    TxtSupplierCode.Text = DtDisp.Rows[0]["SupplierCode"].ToString();
                    TxtSupplierName.Text = DtDisp.Rows[0]["SupplierName"].ToString();
                    TxtTotalAmount.Text = DtDisp.Rows[0]["TotalAmount"].ToString();
                    TxtAmountInWords.Text = DtDisp.Rows[0]["AmountInWords"].ToString();
                    TxtRemarks.Text = DtDisp.Rows[0]["Remarks"].ToString();
                    txtGoodsValue.Text = DtDisp.Rows[0]["GoodsValue"].ToString();
                    txtServiceValue.Text = DtDisp.Rows[0]["ServiceValue"].ToString();
                    txtOtherValue.Text = DtDisp.Rows[0]["OtherValue"].ToString();
                    cmbSeriveType.Text = DtDisp.Rows[0]["ServiceType"].ToString();
                    txtTaxableValuePer.Text = DtDisp.Rows[0]["TaxableValuePer"].ToString();
                    txtTaxableValue.Text = DtDisp.Rows[0]["TaxableValueAmount"].ToString();
                    txtProviderPer.Text = DtDisp.Rows[0]["ProviderValuePer"].ToString();
                    txtProviderValue.Text = DtDisp.Rows[0]["ProviderValueAmount"].ToString();
                    txtRecipientPer.Text = DtDisp.Rows[0]["RecipientPer"].ToString();
                    txtRecipientValue.Text = DtDisp.Rows[0]["Recipientvalue"].ToString();
                    txtServiceTaxApplicable.Text = DtDisp.Rows[0]["ServiceTaxYesNo"].ToString();
                    if (DtDisp.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = DtDisp.Rows[0]["CancelReason"].ToString();
                    cmbtds.Text = DtDisp.Rows[0]["TDSYN"].ToString();
                    txtTdsTypeCode.Text = DtDisp.Rows[0]["TDSTypeCode"].ToString();
                    txtTdsTypeName.Text = DtDisp.Rows[0]["TDSTypeName"].ToString();
                    TxtTDSPer.Text = DtDisp.Rows[0]["TDSPer"].ToString();
                    TxtTDSAmt.Text = DtDisp.Rows[0]["TDSAmount"].ToString();
                    txtTdsValue.Text = DtDisp.Rows[0]["TDSValue"].ToString();
                    txtTds30kvalue.Text = DtDisp.Rows[0]["Below30000PerAnnum"].ToString();
                    txtTdsAdvance.Text = DtDisp.Rows[0]["TDSDeducted"].ToString();
                    txttransporter.Text = DtDisp.Rows[0]["TransPorter"].ToString();
                    txtMaterial.Text = DtDisp.Rows[0]["Material"].ToString();
                    txtOthers.Text = DtDisp.Rows[0]["Others"].ToString();
                    txtReimbursement.Text = DtDisp.Rows[0]["TDSReimbursement"].ToString();
                    txtServiceTaxAmt.Text = DtDisp.Rows[0]["ServiceTax"].ToString();
                    TxtSubTot.Text = DtDisp.Rows[0]["SubTotal"].ToString();


                    txtEdTaxPer.Text = DtDisp.Rows[0]["EdPerchentage"].ToString();
                    TxtEdAmount.Text = DtDisp.Rows[0]["EdAmount"].ToString();
                    TxtCessPer.Text = DtDisp.Rows[0]["CessPerchentage"].ToString();
                    TxtCessAmt.Text = DtDisp.Rows[0]["CessAmount"].ToString();
                    TxtShCessPer.Text = DtDisp.Rows[0]["ShCessPerchentage"].ToString();
                    TxtShCessAmt.Text = DtDisp.Rows[0]["ShCessAmount"].ToString();
                    txtCVDPer.Text = DtDisp.Rows[0]["CVDPerchentage"].ToString();
                    txtCVDAmount.Text = DtDisp.Rows[0]["CVDAmount"].ToString();
                    txtAdditionalDuty.Text = DtDisp.Rows[0]["AddtionalAmount"].ToString();
                    CmbSTType.Text = DtDisp.Rows[0]["StType"].ToString();
                    TxtSTPer.Text = DtDisp.Rows[0]["StPerchentage"].ToString();
                    TxtSTAmt.Text = DtDisp.Rows[0]["StAmount"].ToString();

                    txtEDDesCode.Text = DtDisp.Rows[0]["EdDesCode"].ToString();
                    txtEdDesName.Text = DtDisp.Rows[0]["EdDesName"].ToString();

                    txtEdAccCode.Text = DtDisp.Rows[0]["EdLedgerCode"].ToString();
                    txtEdAccName.Text = DtDisp.Rows[0]["EdLedgerName"].ToString();
                    txtCessAccCode.Text = DtDisp.Rows[0]["CessLedgerCode"].ToString();
                    txtCessAccName.Text = DtDisp.Rows[0]["CessLedgerName"].ToString();
                    txtShCessAccCode.Text = DtDisp.Rows[0]["ShLedgerCode"].ToString();
                    txtShCessAccName.Text = DtDisp.Rows[0]["ShLedgerName"].ToString();
                    txtTaxDesCode.Text = DtDisp.Rows[0]["TaxDesCode"].ToString();
                    txttaxDescriptionName.Text = DtDisp.Rows[0]["TaxDesName"].ToString();
                    txtTaxAccCode.Text = DtDisp.Rows[0]["TaxLedgerCode"].ToString();
                    txtTaxAccName.Text = DtDisp.Rows[0]["TaxLedgerName"].ToString();
                    txtvoucherType.Text = DtDisp.Rows[0]["VoucherType"].ToString();
                    Grandtcstotal.Text = DtDisp.Rows[0]["TcsGrandTotal"].ToString();
                    cmbRef.Text = DtDisp.Rows[0]["TcsRef"].ToString();
                  
                   
                    if (Convert.ToString(DtDisp.Rows[0]["InvoiceFromDate"]) != "")
                    {
                        TxtInvoiceFrom.Text = Convert.ToDateTime(DtDisp.Rows[0]["InvoiceFromDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtInvoiceFrom.Text = "";
                    }
                    if (Convert.ToString(DtDisp.Rows[0]["InvoiceToDate"]) != "")
                    {

                        TxtInvoiceTo.Text = Convert.ToDateTime(DtDisp.Rows[0]["InvoiceToDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtInvoiceTo.Text = "";
                    }
                    TxtSItemCode.Text = DtDisp.Rows[0]["ItemCode"].ToString();

                    if (DtDisp.Rows[0]["FormReceived"].ToString() == "1")
                    {
                        ChkFormReceived.Checked = true;
                    }
                    else
                    {
                        ChkFormReceived.Checked = false;
                    }
                    if (Convert.ToString(DtDisp.Rows[0]["FormReceivedDate"]) == "")
                    {
                        TxtFormRecvDt.Text = "";
                    }

                    if (DtDisp.Rows[0]["ExEligible"].ToString() == "1")
                    {
                        chkEdEligible.Checked = true;
                    }
                    else
                    {
                        chkEdEligible.Checked = false;
                    }

                    if (DtDisp.Rows[0]["SalesEligible"].ToString() == "1")
                    {
                        chkSaleTaxEligible.Checked = true;
                    }
                    else
                    {
                        chkSaleTaxEligible.Checked = false;
                    }

                    if (DtDisp.Rows[0]["EdInclude"].ToString() == "1")
                    {
                        ChkEdIncluded.Checked = true;
                    }
                    else
                    {
                        ChkEdIncluded.Checked = false;
                    }


                    if (DtDisp.Rows[0]["SerValueBased"].ToString() == "1")
                    {
                        ChkServiceValue.Checked = true;
                    }
                    else
                    {
                        ChkServiceValue.Checked = false;
                    }
                    if (DtDisp.Rows[0]["CheckTcs"].ToString() == "1")
                    {
                        chktcs.Checked = true;
                    }
                    else
                    {
                        chktcs.Checked = false;
                    }



                    

                }
                DtDisp.Dispose();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtTable(string DebitNoteNo, String Type)
        {
            try
            {
                GrdDebitNote.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
               // string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                dt = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectDt", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdDebitNote.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDebitNote.Rows.Add();
                        GrdDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["AgainstRef"].ToString();
                        GrdDebitNote.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                        GrdDebitNote.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                        GrdDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["BalanceAmount"].ToString();
                        //GrdDebitNote.Rows[i].Cells[5].Value = Convert.ToInt16(dt.Rows[i]["SelectCheck"].ToString());
                        GrdDebitNote.Rows[i].Cells[6].Value = dt.Rows[i]["DebitAmount"].ToString();
                        GrdDebitNote.Rows[i].Cells[7].Value = dt.Rows[i]["Balance"].ToString();
                        GrdDebitNote.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                        GrdDebitNote.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();

                      
                        GrdDebitNote.Rows[i].Cells[11].Value = dt.Rows[i]["GSTPercentage"].ToString();
                        GrdDebitNote.Rows[i].Cells[15].Value = dt.Rows[i]["GSTTaxCode"].ToString();
                        GrdDebitNote.Rows[i].Cells[16].Value = dt.Rows[i]["CGSTAccCode"].ToString();
                        GrdDebitNote.Rows[i].Cells[17].Value = dt.Rows[i]["SGSTAccCode"].ToString();
                        GrdDebitNote.Rows[i].Cells[18].Value = dt.Rows[i]["IGSTAccCode"].ToString();

                        GrdDebitNote.Rows[i].Cells[12].Value = dt.Rows[i]["CGST"].ToString();
                        GrdDebitNote.Rows[i].Cells[13].Value = dt.Rows[i]["SGST"].ToString();
                        GrdDebitNote.Rows[i].Cells[14].Value = dt.Rows[i]["IGST"].ToString();
                        if (chktcs.Checked == true)
                        {
                            GrdDebitNote.Rows[i].Cells[19].Value = dt.Rows[i]["TCSAmount"].ToString();
                        }
                      
                        GrdDebitNote.Rows[i].Cells[20].Value = dt.Rows[i]["Description"].ToString();
                        GrdDebitNote.Rows[i].Cells[21].Value = dt.Rows[i]["HSNNO"].ToString();
                    }
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInvoice(string DebitNoteNo, String Type)
        {
            try
            {

                DataTable dt = new DataTable();
                // string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                dt = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectInvoice", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                GridInvoice.Rows.Count = 1;
                if (row > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["BillNo"].ToString()) != "")
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GridInvoice.Rows.Add();
                            GridInvoice[i + 1, 1] = dt.Rows[i]["BillNo"].ToString();
                            GridInvoice[i + 1, 2] = dt.Rows[i]["BillDate"].ToString();
                            GridInvoice[i + 1, 3] = dt.Rows[i]["PartNo"].ToString();
                            GridInvoice[i + 1, 5] = dt.Rows[i]["PartName"].ToString();

                            GridInvoice[i + 1, 6] = dt.Rows[i]["Qty"].ToString();
                            GridInvoice[i + 1, 7] = dt.Rows[i]["Rate"].ToString();
                            GridInvoice[i + 1, 8] = dt.Rows[i]["NewRate"].ToString();
                            GridInvoice[i + 1, 9] = dt.Rows[i]["DiffRate"].ToString();
                            GridInvoice[i + 1, 10] = dt.Rows[i]["Amount"].ToString();

                            GridInvoice[i + 1, 11] = dt.Rows[i]["TaxPer"].ToString();
                            GridInvoice[i + 1, 12] = dt.Rows[i]["CGSTPer"].ToString();
                            GridInvoice[i + 1, 13] = dt.Rows[i]["CGSTAmt"].ToString();
                            GridInvoice[i + 1, 14] = dt.Rows[i]["SGSTPer"].ToString();
                            GridInvoice[i + 1, 15] = dt.Rows[i]["SGSTAmt"].ToString();
                            GridInvoice[i + 1, 16] = dt.Rows[i]["IGSTPer"].ToString();
                            GridInvoice[i + 1, 17] = dt.Rows[i]["IGSTAmt"].ToString();
                            GridInvoice[i + 1, 18] = dt.Rows[i]["UGSTPer"].ToString();
                            GridInvoice[i + 1, 19] = dt.Rows[i]["UGSTAmt"].ToString();
                            GridInvoice[i + 1, 20] = dt.Rows[i]["GrnNo"].ToString();
                            GridInvoice[i + 1, 21] = dt.Rows[i]["GrnDate"].ToString();
                            GridInvoice[i + 1, 22] = dt.Rows[i]["RectQty"].ToString();
                            //GridInvoice[i + 1, 20] = dt.Rows[i]["SubTotal"].ToString();

                        }
                        //CalTotal();
                    }
                }
                SW.SWRowHeaderNocomp(GridInvoice);
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void DisplayAccountDtTable(string DebitNoteNo, String Type)
        {
            try
            {
                GrdAccount.Rows.Clear();
              //  string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                dt = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectAccountDt", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdAccount.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdAccount.Rows.Add();
                        GrdAccount.Rows[i].Cells[0].Value = dt.Rows[i]["ByTo"].ToString();
                        GrdAccount.Rows[i].Cells[1].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdAccount.Rows[i].Cells[2].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdAccount.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                        GrdAccount.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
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



        public void DisplayPendingDetails(string DebitNoteNo, String Type)
        {
            try
            {
                GrdPndDebitNote.Rows.Clear();
                dtDebitDet.Rows.Clear();
                DataRow DRow5 = null;
                DataTable dtm=new DataTable();
               // string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                dtm = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectDt1", "", "", "", "", "", "");
                if (dtm.Rows.Count > 0)
                {
                    for (int i = 0; i <= dtm.Rows.Count - 1; i++)
                    {
                        DRow5 = dtDebitDet.NewRow();
                        DRow5["DebitNoteNo"] = dtm.Rows[i]["DebitNoteNo"].ToString();
                        DRow5["PartyCode"] = dtm.Rows[i]["PartyCode"].ToString();
                        DRow5["PartyName"] = dtm.Rows[i]["PartyName"].ToString();
                        DRow5["BillNo"] = dtm.Rows[i]["BillNo"].ToString();
                        DRow5["BillDate"] = Convert.ToDateTime(dtm.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        DRow5["BillAmount"] = dtm.Rows[i]["BillAmount"].ToString();
                        DRow5["AdvisedQty"] = dtm.Rows[i]["AdvisedQty"].ToString();
                        DRow5["ReceivedQty"] = dtm.Rows[i]["ReceivedQty"].ToString();
                        DRow5["DiffQty"] = dtm.Rows[i]["DiffQty"].ToString();
                        DRow5["Rate"] = dtm.Rows[i]["Rate"].ToString();
                        DRow5["RateDiff"] = dtm.Rows[i]["RateDiff"].ToString();
                        DRow5["DebitAmt"] = dtm.Rows[i]["DebitAmt"].ToString();
                        DRow5["ChkSelect"] = dtm.Rows[i]["ChkSelect"].ToString();
                        DRow5["VoucherNo"] = dtm.Rows[i]["VoucherNo"].ToString();
                        DRow5["GRNNo"] = dtm.Rows[i]["GRNNo"].ToString();
                        DRow5["MaterialCode"] = dtm.Rows[i]["MaterialCode"].ToString();
                        DRow5["PONo"] = dtm.Rows[i]["PONo"].ToString();
                        DRow5["AccRate"] = dtm.Rows[i]["AccRate"].ToString();
                        DRow5["AccValue"] = dtm.Rows[i]["AccValue"].ToString();
                        DRow5["SlNo"] = dtm.Rows[i]["SlNo"].ToString();
                        dtDebitDet.Rows.Add(DRow5);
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

        public void DisplayCostCenter(string DebitNoteNo, String Type)
        {
            try
            {
               // string DebitNoteNo = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                DtCost = BL.SelectNonAccDebitNote(DebitNoteNo, "SelectCostDt", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void FillGrid(string Load)
        {
            try
            {
                //GrdSDebitNote.Rows.Clear();
                DataTable dtn = new DataTable();
                if (Load != "Load")
                {
                    dtn = BL.SelectNonAccDebitNote("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
                }
                else
                {
                    dtn = BL.SelectNonAccDebitNote("", "FillGrid1", MdlAuto.StrAccYear, "", "", "", "", "");
                }
                if (dtn.Rows.Count > 0)
                {

                    GrdSDebitNote.AutoGenerateColumns = false;
                    GrdSDebitNote.DataSource = dtn;
                    SW.SWRowHeaderNo(GrdSDebitNote);
                }
                if (dtn.Rows.Count == 0)
                {
                    GrdSDebitNote.AutoGenerateColumns = false;
                    GrdSDebitNote.DataSource = dtn;
                    GrdSDebitNote.Refresh();
                }

                  /*  for (int i = 0; i < dtn.Rows.Count; i++)
                    {
                        GrdSDebitNote.Rows.Add();
                        GrdSDebitNote.Rows[i].Cells[0].Value = dtn.Rows[i]["DebitNoteNo"].ToString();
                        GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dtn.Rows[i]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSDebitNote.Rows[i].Cells[2].Value = dtn.Rows[i]["SupplierCode"].ToString();
                        GrdSDebitNote.Rows[i].Cells[3].Value = dtn.Rows[i]["SupplierName"].ToString();
                        GrdSDebitNote.Rows[i].Cells[4].Value = dtn.Rows[i]["TotalAmount"].ToString();
                    }*/
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDebitNote_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (chktcs.Checked == false)
                {


                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdDebitNote, 0, 13);
                    }

                    if (e.KeyCode == Keys.F1)
                    {
                        if (CmbPartyType.Text == "Customer")
                        {
                            if (GrdDebitNote.CurrentCell.ColumnIndex == 1)
                            {
                                Callsearch("Bill");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                            if (GrdDebitNote.CurrentCell.ColumnIndex == 11)
                            {
                                Callsearch("GSTTax");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                            if (GrdDebitNote.CurrentCell.ColumnIndex == 21)
                            {
                                Callsearch("HSNNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                        }
                        else
                        {


                            if (GrdDebitNote.CurrentCell.ColumnIndex == 1)
                            {
                                Callsearch("Bill");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                            if (GrdDebitNote.CurrentCell.ColumnIndex == 11)
                            {
                                Callsearch("GSTTax");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                            if (GrdDebitNote.CurrentCell.ColumnIndex == 21)
                            {
                                Callsearch("HSNNO");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                FrmV.ShowDialog(this);
                            }
                        }

                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        SW.STRowDelete(GrdDebitNote);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdDebitNote.Rows.Insert(GrdDebitNote.CurrentRow.Index, DataGrid);
                    }
                    SW.SWRowHeaderNo(GrdDebitNote);
                }
                else
                {
                    if (GrdDebitNote.CurrentCell.ColumnIndex == 11)
                    {
                        Callsearch("TCStax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
                    }
                    if (GrdDebitNote.CurrentCell.ColumnIndex == 21)
                    {
                        Callsearch("HSNNO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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



        private void GrdDebitNote_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (chktcs.Checked == false)
                {




                    //if (Convert.ToString(GrdDebitNote.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdDebitNote.CurrentRow.Cells[0].Value) == null)
                    //{
                    //    GrdDebitNote.CurrentRow.Cells[0].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[1].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[2].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[3].ReadOnly = true;
                    //}
                    //else
                    //{
                    //    GrdDebitNote.CurrentRow.Cells[0].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[1].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[2].ReadOnly = true;
                    //    GrdDebitNote.CurrentRow.Cells[3].ReadOnly = false;
                    //    GrdDebitNote.CurrentRow.Cells[4].ReadOnly = false;
                    //    GrdDebitNote.CurrentRow.Cells[1].ReadOnly = true;
                    //}

                    LblRowInsert.Visible = true;
                    if (GrdDebitNote.RowCount > 1)
                    {
                        lblrow.Visible = true;
                    }
                    else
                    {
                        lblrow.Visible = false;
                    }
                    SubTotal();
                    Validateds();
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

        private void TbCtrlDebitNote_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlDebitNote.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdDebitNote.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    Grandtcstotal.Clear();
                    GridInvoice.Rows.Count = 1;
                    TxtSubTot.Clear();
                  
                    SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    EnterLeave();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SEnterLeave();
                    FillGrid("");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        GrdDebitNote.Rows.Clear();
                        GrdAccount.Rows.Clear();
                        GridInvoice.Rows.Count = 1;
                        Grandtcstotal.Clear();
                        TxtSubTot.Clear();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        StrAction = "Save";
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSDebitNoteNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FillGrid("Load");
                SEnterLeave();
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Debit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Debit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //if (TxtSDebitNoteNo.Text != "")
                //{
                //    dt = BL.SelectDebitNote(TxtSDebitNoteNo.Text,"TextChanged","","","","","","");
                //    if (dt.Rows.Count>0)
                //    {
                //        GrdSDebitNote.Rows.Clear();
                //       for(int i=0;i<dt.Rows.Count;i++)
                //        {
                //            GrdSDebitNote.Rows.Add();
                //            GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["DebitNoteNo"].ToString();
                //            GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                //            GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                //            GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                //            GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(TxtSDebitNoteNo, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtTotalAmount.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Amtwords;
                Amtwords = SW.SWAmtToWord(Convert.ToString(TxtTotalAmount.Text));
                TxtAmountInWords.Text = Amtwords.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDebitNoteDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                CodeGennew();
                CheckDate(TxtDebitNoteDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSDebitNote_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //try
            //{
              
            //        SW.SWRowHeaderNo(GrdSDebitNote);
             
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdSDebitNote_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt ("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSDebitNoteNo.Text == "")
                            {
                                dt = BL.SelectNonAccDebitNote("", "FromDt", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrAccYear);
                            }
                            else if (TxtSDebitNoteNo.Text != "")
                            {
                                dt = BL.SelectNonAccDebitNote(TxtSDebitNoteNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrAccYear);
                            }
                           // GrdSDebitNote.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                                GrdSDebitNote.AutoGenerateColumns = false;
                                GrdSDebitNote.DataSource = dt;
                                SW.SWRowHeaderNo(GrdSDebitNote);

                                /*for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdSDebitNote.Rows.Add();
                                    GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["DebitNoteNo"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                                }*/
                            }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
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

        private void SubTotal()
        {
            try
            {
                DtAccountDet.Rows.Clear();
                Double _Amount, _GridAmount, _TotalAmt, GST, GST1, CGST, SGST, IGST, UTGST;
                _Amount = 0; _TotalAmt = 0; GST = 0; GST1 = 0; CGST = 0; SGST = 0; IGST = 0; UTGST = 0;

                if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary") && CmbPartyType.Text == "Customer")
                {
                    //double _Suprate = 0.00, _Supamt = 0.00, _Supdbamt = 0.00, _Totsupamt = 0.00;
                    //GrdDebitNote.Columns[7].Visible = false;
                    //GrdDebitNote.Columns[3].HeaderText = "Quantity";
                    //GrdDebitNote.Columns[4].HeaderText = "Rate";

                    //for (int i = 0; i < GrdDebitNote.Rows.Count - 1; i++)
                    //{
                    //    if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value) != 0 && Convert.ToDouble(GrdDebitNote.Rows[i].Cells[4].Value) != 0)
                    //    {


                    //        _Suprate = Convert.ToDouble(GrdDebitNote[i + 1, 3]);
                    //        _Supamt = Convert.ToDouble(GrdDebitNote[i + 1, 4]);
                    //        _Supdbamt = (_Suprate * _Supamt);
                    //        _Totsupamt = _Totsupamt + _Supdbamt;
                    //        GrdDebitNote.Rows[i].Cells[6].Value = _Totsupamt;
                    //        //GrdDebitNote[i + 1, 6] = Convert.ToString(_Totsupamt);                 
                    //        GrdDebitNote.Columns[6].ReadOnly = true;

                    //    }
                    //}
                    //CalTCSamt();
                    CalSupTotal();
                }
                else  if (CmbPartyType.Text == "Customer")
                {
                    for (int i = 0; i < GrdDebitNote.RowCount - 1; i++)
                    {
                        //if (Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value) == "New Ref." && txtvoucherType.Text == "General")
                        //{
                        //    GrdDebitNote.Rows[i].Cells[2].Value = TxtDebitNoteDate.Text;
                        //    if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value) > 0)
                        //    {
                        //        GrdDebitNote.Rows[i].Cells[4].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                        //        GrdDebitNote.Rows[i].Cells[5].Value = true;
                        //        GrdDebitNote.Rows[i].Cells[6].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                        //        GrdDebitNote.Rows[i].Cells[7].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                        //        GrdDebitNote.Rows[i].Cells[8].Value = "Debit";
                        //    }
                        //}
                        _Amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);
                        GrdDebitNote.Rows[i].Cells[6].Value = Convert.ToDouble(_Amount);
                       // _GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        _GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value); //+ Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        GrdDebitNote.Rows[i].Cells[6].Value = _GridAmount;
                        _GridAmount =_GridAmount+  Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                       
                        _TotalAmt = _TotalAmt + _GridAmount;
                        //By Teenu
                       // GrdDebitNote.Rows[i].Cells[0].Value = "Against Ref.";
                        GrdDebitNote.Rows[i].Cells[8].Value = "Debit";
                        /*------------GST Calculation------------------*/
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) > 0.00)
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            }
                            if (TxtSupplierCode.Text != "")
                            {
                                VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtSupplierCode.Text);
                            }
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);
                            }
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = 0.00;
                        }
                        GrdDebitNote.Rows[i].Cells["CGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["SGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["IGST"].Value =(_Amount * GST1) / 100;

                        CGST = CGST + (_Amount * GST) / 100;
                        SGST = SGST + (_Amount * GST) / 100;
                        IGST = IGST + (_Amount * GST1) / 100;
                        UTGST = 0.00;

                        string strAccCode = "";
                        string strAccName = "";
                        string MainCode = "";
                        String GSTName = "";
                        double amount = 0;
                        DataRow DRow8;

                         if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[0].Cells[0].Value)))
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value)))
                            {

                                MainCode = Convert.ToString(GrdDebitNote.Rows[i].Cells["TaxCode"].Value);
                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);

                                int js = 0;
                                if (LState == VState)
                                {
                                    js = 2;
                                }
                                else
                                {
                                    js = 1;
                                }
                                for (int j = 0; j < js; j++)
                                {

                                    if (js == 2)
                                    {

                                        if (!string.IsNullOrEmpty(MainCode))
                                        {
                                            if (j == 0)
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "CGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["CGST"].Value);
                                            }
                                            else
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "SGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["SGST"].Value);
                                            }
                                        }
                                        else
                                        {
                                            strAccCode = ""; strAccName = ""; amount = 0.00;
                                        }
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode);
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "IGST";
                                        amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["IGST"].Value);
                                    }

                                    DRow8 = DtAccountDet.NewRow();
                                    DRow8["ProductCode"] = Convert.ToString(strAccCode);
                                    DRow8["MainGroup"] = Convert.ToString(GSTName);
                                    DRow8["AccCode"] = Convert.ToString(strAccCode);
                                    DRow8["AccName"] = Convert.ToString(strAccName);
                                    DRow8["Value"] = Convert.ToDouble(amount);
                                    DtAccountDet.Rows.Add(DRow8);
                                }
                            }
                        }
                    }
                    TxtTotalAmount.Text = (_TotalAmt.ToString());
                    Digit();
                }


              
                else
                {
                    for (int i = 0; i < GrdDebitNote.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value) == "New Ref." && txtvoucherType.Text == "General")
                        {
                            GrdDebitNote.Rows[i].Cells[2].Value = TxtDebitNoteDate.Text;
                            if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value) > 0)
                            {
                                GrdDebitNote.Rows[i].Cells[4].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                                GrdDebitNote.Rows[i].Cells[5].Value = true;
                                GrdDebitNote.Rows[i].Cells[6].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                                GrdDebitNote.Rows[i].Cells[7].Value = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                                GrdDebitNote.Rows[i].Cells[8].Value = "Debit";
                            }
                        }
                        _Amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);
                        GrdDebitNote.Rows[i].Cells[6].Value = Convert.ToDouble(_Amount);
                        //_GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        _GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value); //+ Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        GrdDebitNote.Rows[i].Cells[6].Value = _GridAmount;
                        _GridAmount = _GridAmount + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        _TotalAmt = _TotalAmt + _GridAmount;
                        GrdDebitNote.Rows[i].Cells[8].Value = "Debit";
                        /*------------GST Calculation------------------*/
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) > 0.00)
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            }
                            if (TxtSupplierCode.Text != "")
                            {
                                VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtSupplierCode.Text);
                            }
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);
                            }
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = 0.00;
                        }
                        GrdDebitNote.Rows[i].Cells["CGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["SGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["IGST"].Value = (_Amount * GST1) / 100;

                        CGST = CGST + (_Amount * GST) / 100;
                        SGST = SGST + (_Amount * GST) / 100;
                        IGST = IGST + (_Amount * GST1) / 100;
                        UTGST = 0.00;

                        string strAccCode = "";
                        string strAccName = "";
                        string MainCode = "";
                        String GSTName = "";
                        double amount = 0;
                        DataRow DRow8;

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[0].Cells[0].Value)))
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value)))
                            {

                                MainCode = Convert.ToString(GrdDebitNote.Rows[i].Cells["TaxCode"].Value);
                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);

                                int js = 0;
                                if (LState == VState)
                                {
                                    js = 2;
                                }
                                else
                                {
                                    js = 1;
                                }
                                for (int j = 0; j < js; j++)
                                {

                                    if (js == 2)
                                    {

                                        if (!string.IsNullOrEmpty(MainCode))
                                        {
                                            if (j == 0)
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "CGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["CGST"].Value);
                                            }
                                            else
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "SGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["SGST"].Value);
                                            }
                                        }
                                        else
                                        {
                                            strAccCode = ""; strAccName = ""; amount = 0.00;
                                        }
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode);
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "IGST";
                                        amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["IGST"].Value);
                                    }

                                    DRow8 = DtAccountDet.NewRow();
                                    DRow8["ProductCode"] = Convert.ToString(strAccCode);
                                    DRow8["MainGroup"] = Convert.ToString(GSTName);
                                    DRow8["AccCode"] = Convert.ToString(strAccCode);
                                    DRow8["AccName"] = Convert.ToString(strAccName);
                                    DRow8["Value"] = Convert.ToDouble(amount);
                                    DtAccountDet.Rows.Add(DRow8);
                                }
                            }
                        }
                    }
                    TxtTotalAmount.Text = (_TotalAmt.ToString());
                    Digit();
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

        private void Validateds()
        {
            try
            {
                //double BALANCE = 0;
                //double CREDIT = 0;
                //for (int intk = 0; intk <= GrdDebitNote.Rows.Count - 2; intk++)
                //{
                //    BALANCE = BALANCE + Convert.ToDouble(GrdDebitNote.Rows[intk].Cells[3].Value);
                //    CREDIT = CREDIT + Convert.ToDouble(GrdDebitNote.Rows[intk].Cells[4].Value);
                //    if (Convert.ToString(GrdDebitNote.CurrentRow.Cells[4].Value) != "" && Convert.ToString(GrdDebitNote.CurrentRow.Cells[4].Value) != null)
                //    {
                //        if (Convert.ToDouble(CREDIT) > Convert.ToDouble(BALANCE))
                //        {
                //            MessageBox.Show("Credit Amount Should not Be Greater Then Balance Amount", SW.strCompanyName);
                //            GrdDebitNote.CurrentRow.Cells[4].Value = "";

                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSDebitNoteNo.Text == "")
                            {
                                dt = BL.SelectNonAccDebitNote("", "FromDt", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrAccYear);
                            }
                            else if (TxtSDebitNoteNo.Text != "")
                            {
                                dt = BL.SelectNonAccDebitNote(TxtSDebitNoteNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text, "", "", MdlAuto.StrAccYear);
                            }
                           // GrdSDebitNote.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                GrdSDebitNote.AutoGenerateColumns = false;
                                GrdSDebitNote.DataSource = dt;
                                SW.SWRowHeaderNo(GrdSDebitNote);

                               /* for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSDebitNote.Rows.Add();
                                    GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["DebitNoteNo"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                                    GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                                }*/
                            }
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

        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Party");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Party");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupplierCode_Leave(object sender, EventArgs e)
        {
            
        }

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Debit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPartyType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPartyType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdAccount.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("ToAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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

        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {


            try
            {
                if (TxtSupplierCode.Text != "" || TxtSupplierName.Text != "")
                {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == null)
                    {
                        GrdAccount.CurrentRow.Cells[1].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[2].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GrdAccount.CurrentRow.Cells[1].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[2].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                    }
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && GrdAccount.CurrentRow.Cells[0].Value != null)
                {
                    string firstcell = null;
                    firstcell = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                    if (!string.IsNullOrEmpty(firstcell))
                    {
                        if (firstcell == "TO")
                        {
                            MessageBox.Show("Invalid Entry. Entry must start with By", SW.strCompanyName);
                            GrdAccount.CurrentRow.Cells[0].Value = "";
                            return;
                        }
                    }
                    int count = 0;
                    int count1 = 0;
                    double sum = 0;
                    count = GrdAccount.Rows.Count;
                    string[] str = new string[count - 1];
                    for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                    {
                        str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                    }
                    for (int intj = 0; intj <= str.Length - 1; intj++)
                    {
                        if (str[intj] == "BY")
                        {
                            count1 = count1 + 1;
                        }
                        if (count1 > 1)
                        {
                            MessageBox.Show("There is only one BY");
                            GrdAccount.CurrentRow.Cells[0].Value = "";
                        }
                    }


                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                    {
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                    {
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                    }

                    string ASTR = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                    Array.Clear(str, 0, str.Length);

                    ////if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                    ////{
                    ////    for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                    ////    {
                    ////        sum = sum + Convert.ToDouble(GrdAccount.Rows[intk].Cells[4].Value);
                    ////        if (Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != null)
                    ////        {
                    ////            if (Convert.ToDouble(sum) > Convert.ToDouble(TxtTotalAmount.Text))
                    ////            {
                    ////                MessageBox.Show("Credit Not Greater Then Debit", SW.strCompanyName);
                    ////                GrdAccount.CurrentRow.Cells[4].Value = "";
                    ////            }
                    ////        }
                    ////    }
                    ////    //GrdAccount.CurrentRow.Cells[4].Value = sum;
                    ////}


                    if (GrdAccount.CurrentCell.ColumnIndex == 1)
                    {
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                        {
                            LblGrdAccF1Help.Visible = true;
                        }
                    }
                    else
                    {
                        LblGrdAccF1Help.Visible = false;
                    }
                }
                LblAccInsertF3.Visible = true;
                if (GrdAccount.RowCount > 1)
                {
                    LblAccDeleteF2.Visible = true;
                }
                else
                {
                    LblAccDeleteF2.Visible = false;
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

        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }
                else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }

                string firstcell = null;
                firstcell = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                if (!string.IsNullOrEmpty(firstcell))
                {
                    if (firstcell == "TO")
                    {
                        MessageBox.Show("Invalid Entry. Entry must start with By", SW.strCompanyName);
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                        return;
                    }
                }
                int count = 0;
                int count1 = 0;
                double sum = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }
                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "BY")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one BY");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }


                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
                else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }

                string ASTR =Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                Array.Clear(str, 0, str.Length);

                
                //if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                //{
                //    for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                //    {
                //        sum = sum + Convert.ToDouble(GrdAccount.Rows[intk].Cells[4].Value);
                //        if (Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != null)
                //        {
                //            if (Convert.ToDouble(sum) > Convert.ToDouble(TxtTotalAmount.Text))
                //            {
                //                MessageBox.Show("Credit Not Greater Then Debit", SW.strCompanyName);
                //                GrdAccount.CurrentRow.Cells[4].Value = "";
                //            }
                //        }
                //    }
                //    LblAccInsertF3.Visible = false;
                //    //GrdAccount.CurrentRow.Cells[4].Value = sum;
                //}



            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAccount, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdAccount);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAccount.Rows.Insert(GrdAccount.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAccount);
                if (GrdAccount.CurrentCell.ColumnIndex == 0)
                {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "T ")
                    {
                        GrdAccount.CurrentRow.Cells[0].Value = "TO";
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "")
                    {
                        if (GrdAccount.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("ToAccount");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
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

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {                    
                    Callsearch("ToAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.ShowDialog(this);                    
                }
                string firstcell = null;
                firstcell =Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);

                if (!string.IsNullOrEmpty(firstcell))
                {
                    firstcell.ToUpper();
                }

                if (firstcell == "TO")
                {
                    MessageBox.Show("Invalid Entry. Entry must start with BY", SW.strCompanyName);
                    GrdAccount.CurrentRow.Cells[0].Value = "";
                }
                int count = 0;
                int count1 = 0;
                double sum = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] =Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }

                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "BY")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one BY");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }
                string ASTR =Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                Array.Clear(str, 0, str.Length);


                ////if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO")
                ////{
                ////    for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                ////    {
                ////        sum = sum + Convert.ToDouble(GrdAccount.Rows[intk].Cells[4].Value);
                ////        if (Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[4].Value) != null)
                ////        {
                ////            if (Convert.ToDouble(sum) > Convert.ToDouble(TxtTotalAmount.Text))
                ////            {
                ////                MessageBox.Show("Credit Not Greater Then Debit", SW.strCompanyName);
                ////                GrdAccount.CurrentRow.Cells[4].Value = "";
                ////            }
                ////        }
                ////    }
                ////    //GrdAccount.CurrentRow.Cells[4].Value = sum;
                //// }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_Validated(object sender, EventArgs e)
        {
            try
            {
                if (GrdAccount.Rows.Count > 1)
                {
                    int r = GrdAccount.RowCount;
                    allow = Convert.ToString(GrdAccount.Rows[r - 2].Cells[3].Value);
                }
                if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "") && (GrdAccount.CurrentRow.Cells[0].Value != null))
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    string status = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    if (status == "BY")
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = TxtSupplierCode.Text;
                        GrdAccount.CurrentRow.Cells[2].Value = TxtSupplierName.Text;
                        //GrdAccount.CurrentRow.Cells[3].Value = TxtTotalAmount.Text;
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

        private void GrdAccount_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            /*try
            {
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdAccount.Columns[e.ColumnIndex].Selected = false;
                            GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString (GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval =="b" || coval == "BY")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            }
                        }
                    }
                }
                int count = 0;
                int count1 = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }
                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "BY")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one BY");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }
                Array.Clear(str, 0, str.Length);
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void GrdAccount_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAccount.Rows.Count > 1)
                {
                    int r = GrdAccount.RowCount;
                    allow = Convert.ToString(GrdAccount.Rows[r - 2].Cells[3].Value);
                }
                if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "") && (GrdAccount.CurrentRow.Cells[0].Value != null))
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    string status = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    if (status == "BY")
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = TxtSupplierCode.Text;
                        GrdAccount.CurrentRow.Cells[2].Value = TxtSupplierName.Text;
                        if (Convert.ToDouble(GrdAccount.CurrentRow.Cells[3].Value) == 0)
                        {
                            GrdAccount.CurrentRow.Cells[3].Value = TxtTotalAmount.Text;
                        }
                    }

                }
                AccountTotalCal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDebitNote_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDebitNote_Validated(object sender, EventArgs e)
        {
            try
            {
                if (chktcs.Checked == false)
                {


                    SubTotal();
                    Validateds();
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

        private void GrdDebitNote_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (chktcs.Checked == false)
                {


                    if (CmbPartyType.Text == "Customer")
                    {
                    }
                    else
                    {
                        if (GrdDebitNote.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Bill");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
                        }
                        if (GrdDebitNote.CurrentCell.ColumnIndex == 11)
                        {
                            Callsearch("GSTTax");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
                        }
                        if (GrdDebitNote.CurrentCell.ColumnIndex == 21)
                        {
                            Callsearch("HSNNO");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
                        }
                        
                    }
                }
                else
                {
                    if (GrdDebitNote.CurrentCell.ColumnIndex == 11)
                    {
                        Callsearch("TCStax");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
                    }
                    if (GrdDebitNote.CurrentCell.ColumnIndex == 21)
                    {
                        Callsearch("HSNNO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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

        private void TxtDebitNoteDate_Validated(object sender, EventArgs e)
        {
            /*try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "LocationCode",TxtLocationCode.Text);
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtDebitNoteDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtDebitNoteDate.Text = "";
                            MessageBox.Show("Invalid Date");
                        }
                    }
                }
                CheckDate(TxtDebitNoteDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
          /*  try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_DebitNoteHt", "DebitNoteDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtDebitNoteDate.Text).ToString("yyMM"), "LocationCode",TxtLocationCode.Text);
                if (strmaxdate != "")
                {
                    if (Convert.ToDateTime(TxtDebitNoteDate.Text) < Convert.ToDateTime(strmaxdate))
                    {
                        TxtDebitNoteDate.Text = "";
                        MessageBox.Show("Invalid Date");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }*/
        }

        private void FrmNonAccontsDebitNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Debit Note", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Debit Note", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCancel.Checked == true)
                {
                    TxtCancelReason.Tag = "S Cancel Reaason";
                }
                else
                {
                    TxtCancelReason.Tag = "";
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
          
            CodeGen();

        }

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsTypeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);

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

        private void txtTdsTypeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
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

        private void GrdDebitNote_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (chktcs.Checked == false)
            {


                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdDebitNote.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdDebitNote.Rows[e.RowIndex].Cells[6].Value = GrdDebitNote.Rows[e.RowIndex].Cells[4].Value;
                        GrdDebitNote.Rows[e.RowIndex].Cells[8].Value = (Convert.ToDouble(GrdDebitNote.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdDebitNote.Rows[e.RowIndex].Cells[6].Value));
                    }
                    else
                    {
                        GrdDebitNote.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    }

                }
            }
        }


        private void GrdDebitNote_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (chktcs.Checked == false)
            {

                if (e.ColumnIndex == 6)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdDebitNote.Rows[e.RowIndex].Cells[5].Value);
                    SelectVal = 1;
                    if (SelectVal == 1)
                    {
                        GrdDebitNote.Rows[e.RowIndex].Cells[7].Value = (Convert.ToDouble(GrdDebitNote.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdDebitNote.Rows[e.RowIndex].Cells[6].Value));
                    }
                    else
                    {
                        GrdDebitNote.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    }
                }
            }
            else if ((chktcs.Checked == false) && (CmbType.Text == "Supplementry"))
            {

                CalSupTotal();
            }
            else
            {

                CalTCSamt();
            }
        }
        

        private void cmbSeriveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            if (cmbSeriveType.Text == "")
            {
                txtTaxableValuePer.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtRecipientPer.Text = "0.00";
                txtTaxableValue.Text = "0.00";
                txtProviderValue.Text = "0.00";
                txtRecipientValue.Text = "0.00";
            }
            else
            {
                dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
            }
            if (txtServiceValue.Text != "")
            {
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                    {
                        txtTaxableValuePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtTaxableValuePer.Text = "0.00";
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text)).ToString();
                    }
                    if (dt.Rows[0]["Provider"].ToString() != "")
                    {
                        txtProviderPer.Text = Convert.ToDouble(dt.Rows[0]["Provider"].ToString()).ToString();
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }
                    if (dt.Rows[0]["Receipent"].ToString() != "")
                    {
                        txtRecipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtRecipientPer.Text = "0.00";
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }

                }
            }
        }

        private void txtTds30kvalue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTds30kvalue.Text), e);
        }

        private void txtTdsAdvance_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTdsAdvance.Text), e);
        }

        private void txttransporter_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txttransporter.Text), e);
        }

        private void txtMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtMaterial.Text), e);
        }

        private void txtServiceTaxAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtServiceTaxAmt.Text), e);
        }

        private void txtOthers_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtOthers.Text), e);
        }

        private void txtReimbursement_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtReimbursement.Text), e);
        }

        private void txtGoodsValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtGoodsValue.Text), e);
        }

        private void txtServiceValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtServiceValue.Text), e);
        }

        private void txtOtherValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtOtherValue.Text), e);

        }

        private void txtTaxableValuePer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtTaxableValuePer.Text), e);
        }

        private void txtProviderPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtProviderPer.Text), e);
        }

        private void txtRecipientPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(txtRecipientPer.Text), e);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void btnPending_Click(object sender, EventArgs e)
        {
            try
            {
             DataTable DtBills = new DataTable(); 
            GrpDebitNote.Hide();
            GrpPndDebitNote.Show();
            int intbillcount = 0;
            if (dtDebitDet.Rows.Count > 0)
            {
                    GrdPndDebitNote.Rows.Clear();
                    for (int i = 0; i < dtDebitDet.Rows.Count; i++)
                    {
                        GrdPndDebitNote.Rows.Add();
                        GrdPndDebitNote.Rows[intbillcount].Cells[0].Value = dtDebitDet.Rows[i]["PartyCode"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[1].Value = dtDebitDet.Rows[i]["PartyName"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[2].Value = dtDebitDet.Rows[i]["BillNo"].ToString();
                        if (dtDebitDet.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = Convert.ToDateTime(dtDebitDet.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = "";
                        }
                        GrdPndDebitNote.Rows[intbillcount].Cells[4].Value = dtDebitDet.Rows[i]["BillAmount"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[5].Value = dtDebitDet.Rows[i]["AdvisedQty"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[6].Value = dtDebitDet.Rows[i]["ReceivedQty"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[7].Value = dtDebitDet.Rows[i]["DiffQty"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[8].Value = dtDebitDet.Rows[i]["Rate"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[9].Value = dtDebitDet.Rows[i]["RateDiff"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[10].Value = Convert.ToDouble(dtDebitDet.Rows[i]["DebitAmt"]).ToString("F2");
                        GrdPndDebitNote.Rows[intbillcount].Cells[11].Value = true;
                        GrdPndDebitNote.Rows[intbillcount].Cells[12].Value = dtDebitDet.Rows[i]["VoucherNo"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[13].Value = dtDebitDet.Rows[i]["GRNNo"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[14].Value = dtDebitDet.Rows[i]["MaterialCode"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[15].Value = dtDebitDet.Rows[i]["PONo"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[16].Value = dtDebitDet.Rows[i]["AccRate"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = dtDebitDet.Rows[i]["AccValue"].ToString();
                        intbillcount = intbillcount + 1;
                    }


                    DtBills.Rows.Clear();
                    DtBills = BL.SelectDebitNoePndBill(TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text.Trim(), "c", TxtAccountYear.Text, TxtSupplierCode.Text, "", dtDebitDet);

                    if (DtBills.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtBills.Rows.Count; i++)
                        {
                            GrdPndDebitNote.Rows.Add();
                            GrdPndDebitNote.Rows[intbillcount].Cells[0].Value = DtBills.Rows[i]["PartyCode"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[1].Value = DtBills.Rows[i]["PartyName"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[2].Value = DtBills.Rows[i]["BillNo"].ToString();
                            if (DtBills.Rows[i]["BillDate"].ToString() != null)
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = Convert.ToDateTime(DtBills.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GrdPndDebitNote.Rows[i].Cells[3].Value = "";
                            }
                            GrdPndDebitNote.Rows[intbillcount].Cells[4].Value = SW.SWGet_Name("RoundAmount", "Tbl_PurchaseBillHd", "VoucherNo", DtBills.Rows[i]["VoucherNo"].ToString());  //Convert.ToDouble(DtDisp.Rows[i]["AdvisedQty"].ToString()) * Convert.ToDouble(DtDisp.Rows[i]["Rate"].ToString());
                            GrdPndDebitNote.Rows[intbillcount].Cells[5].Value = DtBills.Rows[i]["AdvisedQty"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[6].Value = DtBills.Rows[i]["ReceivedQty"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[7].Value = DtBills.Rows[i]["DiffQty"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[8].Value = DtBills.Rows[i]["Rate"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[9].Value = DtBills.Rows[i]["DiffRate"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[10].Value = Convert.ToDouble(DtBills.Rows[i]["DebitAmt"]).ToString("F2");
                            GrdPndDebitNote.Rows[intbillcount].Cells[12].Value = DtBills.Rows[i]["VoucherNo"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[13].Value = DtBills.Rows[i]["GRNNo"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[14].Value = DtBills.Rows[i]["MaterialCode"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[15].Value = DtBills.Rows[i]["PoNo"].ToString();
                            double AccRate = Convert.ToDouble(SW.SWGet_NameTwo("AccRate", "Tbl_PurchaseBillItemsDt", "VoucherNo", DtBills.Rows[i]["VoucherNo"].ToString(), "MaterialCode", DtBills.Rows[i]["MaterialCode"].ToString()));
                            GrdPndDebitNote.Rows[intbillcount].Cells[16].Value = AccRate.ToString();
                            if (Convert.ToDouble(DtBills.Rows[i]["DiffQty"]) > 0)
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = Convert.ToDouble(DtBills.Rows[i]["DiffQty"]) * AccRate;
                            }
                            else
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = Convert.ToDouble(DtBills.Rows[i]["ReceivedQty"]) * AccRate;
                            }
                            intbillcount = intbillcount + 1;
                            
                        }


                    }

            }
            else
            {
                FillPndDebitNote(TxtSupplierCode.Text);
            }
            SW.SWRowHeaderNo(GrdPndDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            GrpPndDebitNote.Hide();
            GrpDebitNote.Show();
        }
     
        private void FillPndDebitNote(string strPartyCode)
        {
           
             DataTable DtDisp = new DataTable();
             DtDisp = BL.SelectNonAccDebitNote("", "PndDebitNote", MdlAuto.StrAccYear, "", "", TxtSupplierCode.Text, "", "");
             GrdPndDebitNote.Rows.Clear();
                if (DtDisp.Rows.Count > 0)
                {
             
                    for (int i = 0; i < DtDisp.Rows.Count; i++ )
                    {
                        GrdPndDebitNote.Rows.Add();
                        GrdPndDebitNote.Rows[i].Cells[0].Value = DtDisp.Rows[i]["PartyCode"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[1].Value = DtDisp.Rows[i]["PartyName"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[2].Value = DtDisp.Rows[i]["BillNo"].ToString();
                        if (DtDisp.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdPndDebitNote.Rows[i].Cells[3].Value = Convert.ToDateTime(DtDisp.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdPndDebitNote.Rows[i].Cells[3].Value = "";
                        }
                        GrdPndDebitNote.Rows[i].Cells[4].Value = SW.SWGet_Name("RoundAmount", "Tbl_PurchaseBillHd", "VoucherNo", DtDisp.Rows[i]["VoucherNo"].ToString());  //Convert.ToDouble(DtDisp.Rows[i]["AdvisedQty"].ToString()) * Convert.ToDouble(DtDisp.Rows[i]["Rate"].ToString());
                        GrdPndDebitNote.Rows[i].Cells[5].Value = DtDisp.Rows[i]["AdvisedQty"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[6].Value = DtDisp.Rows[i]["ReceivedQty"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[7].Value = DtDisp.Rows[i]["DiffQty"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[8].Value = DtDisp.Rows[i]["Rate"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[9].Value = DtDisp.Rows[i]["DiffRate"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[10].Value = Convert.ToDouble(DtDisp.Rows[i]["DebitAmt"]).ToString("F2");
                        GrdPndDebitNote.Rows[i].Cells[10].Value = Convert.ToDouble(DtDisp.Rows[i]["DebitAmt"]).ToString("F2");
                        GrdPndDebitNote.Rows[i].Cells[12].Value = DtDisp.Rows[i]["VoucherNo"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[13].Value = DtDisp.Rows[i]["GrnNo"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[14].Value = DtDisp.Rows[i]["MaterialCode"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[15].Value = DtDisp.Rows[i]["PoNo"].ToString();
                        double AccRate = Convert.ToDouble(SW.SWGet_NameTwo("AccRate", "Tbl_PurchaseBillItemsDt", "VoucherNo", DtDisp.Rows[i]["VoucherNo"].ToString(), "MaterialCode", DtDisp.Rows[i]["MaterialCode"].ToString()));
                        GrdPndDebitNote.Rows[i].Cells[16].Value = AccRate.ToString();
                        if (Convert.ToDouble(DtDisp.Rows[i]["DiffQty"]) > 0)
                        {
                            GrdPndDebitNote.Rows[i].Cells[17].Value = Convert.ToDouble(DtDisp.Rows[i]["DiffQty"]) * AccRate;
                        }
                        else
                        {
                            GrdPndDebitNote.Rows[i].Cells[17].Value = Convert.ToDouble(DtDisp.Rows[i]["ReceivedQty"]) * AccRate;
                        }
                    }
                }

        }

        private void TxtPndPartyName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndPartyCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
            FrmV.Show(this);
        }

        private void TxtPndPartyName_Enter(object sender, EventArgs e)
        {
            if (TxtPndPartyName.Text == "Press F1 For Help")
            {
                TxtPndPartyName.Text = "";
                TxtPndPartyName.ForeColor = Color.Black;
            }
        }

        private void TxtPndPartyName_Leave(object sender, EventArgs e)
        {
            if (TxtPndPartyName.Text.Length == 0)
            {
                TxtPndPartyName.Text = "Press F1 For Help";
                TxtPndPartyName.ForeColor = Color.LightGray;
            }
        }

        private void TxtPndPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtPndPartyName.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtPndPartyName.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPndGRNNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndGrnNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
            FrmV.Show(this);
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

        private void TxtPndGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndGrnNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
            FrmV.Show(this);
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

        private void TxtPndBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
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

        private void EnterLeave()
        {
            TxtPndPartyName.ForeColor = Color.Gray;
            TxtPndPartyName.Text = "Press F1 For Help";
            this.TxtPndPartyName.Leave += new System.EventHandler(this.TxtPndPartyName_Leave);
            this.TxtPndPartyName.Enter += new System.EventHandler(this.TxtPndPartyName_Enter);

            TxtPndGRNNo.ForeColor = Color.Gray;
            TxtPndGRNNo.Text = "Press F1 For Help";
            this.TxtPndGRNNo.Leave += new System.EventHandler(this.TxtPndGRNNo_Leave);
            this.TxtPndGRNNo.Enter += new System.EventHandler(this.TxtPndGRNNo_Enter);

            TxtPndBillNo.ForeColor = Color.Gray;
            TxtPndBillNo.Text = "Press F1 For Help";
            this.TxtPndBillNo.Leave += new System.EventHandler(this.TxtPndBillNo_Leave);
            this.TxtPndBillNo.Enter += new System.EventHandler(this.TxtPndBillNo_Enter);

        }

        private void BtnPndProcess_Click(object sender, EventArgs e)
        {
            Emp();
            LoadGrid();
            Emp1();
        }

        private void Emp()
        {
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

        }

        private void Emp1()
        {
            if (TxtPndPartyName.Text == "")
            {
                TxtPndPartyName.ForeColor = Color.Gray;
                TxtPndPartyName.Text = "Press F1 For Help";
                this.TxtPndPartyName.Leave += new System.EventHandler(this.TxtPndPartyName_Leave);
                this.TxtPndPartyName.Enter += new System.EventHandler(this.TxtPndPartyName_Enter);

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


        private void LoadGrid()
        {
            try
            {
                DataTable DtDisp = new DataTable();
                DtDisp = BL.SelectNonAccDebitNote(TxtPndPartyCode.Text, "BtnPndProcess", SW.AccountYear(), TxtPndGRNNo.Text, TxtPndBillNo.Text, "", "", "");
                if (DtDisp.Rows.Count > 0)
                {
                    GrdPndDebitNote.Rows.Clear();
                    for (int i = 0; i < DtDisp.Rows.Count; i++)
                    {
                        GrdPndDebitNote.Rows.Add();
                        GrdPndDebitNote.Rows[i].Cells[0].Value = DtDisp.Rows[i]["PartyCode"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[1].Value = DtDisp.Rows[i]["PartyName"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[2].Value = DtDisp.Rows[i]["BillNo"].ToString();
                        if (DtDisp.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdPndDebitNote.Rows[i].Cells[3].Value = Convert.ToDateTime(DtDisp.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdPndDebitNote.Rows[i].Cells[3].Value = "";
                        }
                        //GrdPndDebitNote.Rows[i].Cells[4].Value = Convert.ToDouble(DtDisp.Rows[i]["AdvisedQty"].ToString()) * Convert.ToDouble(DtDisp.Rows[i]["Rate"].ToString());
                        //GrdPndDebitNote.Rows[i].Cells[5].Value = DtDisp.Rows[i]["AdvisedQty"].ToString();
                        //GrdPndDebitNote.Rows[i].Cells[6].Value = DtDisp.Rows[i]["ReceivedQty"].ToString();
                        //GrdPndDebitNote.Rows[i].Cells[7].Value = DtDisp.Rows[i]["DiffQty"].ToString();
                        //GrdPndDebitNote.Rows[i].Cells[8].Value = DtDisp.Rows[i]["Rate"].ToString();
                        //GrdPndDebitNote.Rows[i].Cells[9].Value = DtDisp.Rows[i]["DiffRate"].ToString();
                        GrdPndDebitNote.Rows[i].Cells[10].Value = Convert.ToDouble(DtDisp.Rows[i]["DebitAmt"]).ToString("F2");
                        GrdPndDebitNote.Rows[i].Cells[12].Value = DtDisp.Rows[i]["VoucherNo"].ToString();
                       // GrdPndDebitNote.Rows[i].Cells[13].Value = DtDisp.Rows[i]["GRNNo"].ToString();
                     //   GrdPndDebitNote.Rows[i].Cells[14].Value = DtDisp.Rows[i]["MaterialCode"].ToString();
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

        private void BtnPndRefresh_Click(object sender, EventArgs e)
        {
            try
            {               
                EnterLeave();
                TxtPndPartyCode.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnshowallfill()
        {
            try
            {

                DataTable DtBills = new DataTable();
                GrpDebitNote.Hide();
                GrpPndDebitNote.Show();
                int intbillcount = 0;
                if (dtDebitDet.Rows.Count > 0)
                {
                    GrdPndDebitNote.Rows.Clear();
                    for (int i = 0; i < dtDebitDet.Rows.Count; i++)
                    {
                        GrdPndDebitNote.Rows.Add();
                        GrdPndDebitNote.Rows[intbillcount].Cells[0].Value = dtDebitDet.Rows[i]["PartyCode"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[1].Value = dtDebitDet.Rows[i]["PartyName"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[2].Value = dtDebitDet.Rows[i]["BillNo"].ToString();
                        if (dtDebitDet.Rows[i]["BillDate"].ToString() != null)
                        {
                            GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = Convert.ToDateTime(dtDebitDet.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = "";
                        }
                        //GrdPndDebitNote.Rows[intbillcount].Cells[4].Value = dtDebitDet.Rows[i]["BillAmount"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[5].Value = dtDebitDet.Rows[i]["AdvisedQty"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[6].Value = dtDebitDet.Rows[i]["ReceivedQty"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[7].Value = dtDebitDet.Rows[i]["DiffQty"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[8].Value = dtDebitDet.Rows[i]["Rate"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[9].Value = dtDebitDet.Rows[i]["RateDiff"].ToString();
                        GrdPndDebitNote.Rows[intbillcount].Cells[10].Value = Convert.ToDouble(dtDebitDet.Rows[i]["DebitAmt"]).ToString("F2");
                        GrdPndDebitNote.Rows[intbillcount].Cells[11].Value = true;
                        GrdPndDebitNote.Rows[intbillcount].Cells[12].Value = dtDebitDet.Rows[i]["VoucherNo"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[13].Value = dtDebitDet.Rows[i]["GRNNo"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[14].Value = dtDebitDet.Rows[i]["MaterialCode"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[15].Value = dtDebitDet.Rows[i]["PONo"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[16].Value = dtDebitDet.Rows[i]["AccRate"].ToString();
                        //GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = dtDebitDet.Rows[i]["AccValue"].ToString();
                        intbillcount = intbillcount + 1;
                    }


                    DtBills.Rows.Clear();
                    DtBills = BL.SelectDebitNoePndBill(TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text.Trim(), "PendingBills", TxtAccountYear.Text, TxtSupplierCode.Text, "", dtDebitDet);

                    if (DtBills.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtBills.Rows.Count; i++)
                        {
                            GrdPndDebitNote.Rows.Add();
                            GrdPndDebitNote.Rows[intbillcount].Cells[0].Value = DtBills.Rows[i]["PartyCode"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[1].Value = DtBills.Rows[i]["PartyName"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[2].Value = DtBills.Rows[i]["BillNo"].ToString();
                            if (DtBills.Rows[i]["BillDate"].ToString() != null)
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[3].Value = Convert.ToDateTime(DtBills.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GrdPndDebitNote.Rows[i].Cells[3].Value = "";
                            }
                          //  GrdPndDebitNote.Rows[intbillcount].Cells[4].Value = SW.SWGet_Name("RoundAmount", "Tbl_PurchaseBillHd", "VoucherNo", DtBills.Rows[i]["VoucherNo"].ToString());  //Convert.ToDouble(DtDisp.Rows[i]["AdvisedQty"].ToString()) * Convert.ToDouble(DtDisp.Rows[i]["Rate"].ToString());
                            //GrdPndDebitNote.Rows[intbillcount].Cells[5].Value = DtBills.Rows[i]["AdvisedQty"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[6].Value = DtBills.Rows[i]["ReceivedQty"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[7].Value = DtBills.Rows[i]["DiffQty"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[8].Value = DtBills.Rows[i]["Rate"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[9].Value = DtBills.Rows[i]["DiffRate"].ToString();
                            GrdPndDebitNote.Rows[intbillcount].Cells[10].Value = Convert.ToDouble(DtBills.Rows[i]["DebitAmt"]).ToString("F2");
                            GrdPndDebitNote.Rows[intbillcount].Cells[12].Value = DtBills.Rows[i]["VoucherNo"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[13].Value = DtBills.Rows[i]["GRNNo"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[14].Value = DtBills.Rows[i]["MaterialCode"].ToString();
                            //GrdPndDebitNote.Rows[intbillcount].Cells[15].Value = DtBills.Rows[i]["PoNo"].ToString();
                            //double AccRate = Convert.ToDouble(SW.SWGet_NameTwo("AccRate", "Tbl_PurchaseBillItemsDt", "VoucherNo", DtBills.Rows[i]["VoucherNo"].ToString(), "MaterialCode", DtBills.Rows[i]["MaterialCode"].ToString()));
                            //GrdPndDebitNote.Rows[intbillcount].Cells[16].Value = AccRate.ToString();
                            /*if (Convert.ToDouble(DtBills.Rows[i]["DiffQty"]) > 0)
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = Convert.ToDouble(DtBills.Rows[i]["DiffQty"]) * AccRate;
                            }
                            else
                            {
                                GrdPndDebitNote.Rows[intbillcount].Cells[17].Value = Convert.ToDouble(DtBills.Rows[i]["ReceivedQty"]) * AccRate;
                            }*/
                            intbillcount = intbillcount + 1;

                        }


                    }

                }
                else
                {
                    FillPndDebitNote(TxtSupplierCode.Text);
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
        private void BtnPndShowAll_Click(object sender, EventArgs e)
        {

            try
            {
                TxtPndPartyCode.Clear();
                TxtPndPartyName.Clear();
                TxtPndGRNNo.Clear();
                TxtPndBillNo.Clear();
                EnterLeave();
                btnshowallfill();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPndDebitNote_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPndDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPndDebitNote_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPndDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_Click(object sender, EventArgs e)
        {

        }

        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Help")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Black;
            }
        }

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text.Length == 0)
            {
                txtSLocationCode.Text = "Press F1 For Help";
                txtSLocationCode.ForeColor = Color.LightGray;
            }
        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SPartyCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
            FrmV.Show(this);
        }

        private void TxtSPartyName_Enter(object sender, EventArgs e)
        {
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
                TxtSPartyName.ForeColor = Color.Black;
            }
        }

        private void TxtSPartyName_Leave(object sender, EventArgs e)
        {
            if (TxtSPartyName.Text.Length == 0)
            {
                TxtSPartyName.Text = "Press F1 For Help";
                TxtSPartyName.ForeColor = Color.LightGray;
            }
        }

        private void TxtSPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSPartyCode.Clear();
                    TxtSPartyName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SPartyCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSPartyCode.Clear();
                TxtSPartyName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SEnterLeave();
                FillGrid("Load");
                txtSLocationName.Clear();
                TxtSPartyCode.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SBillNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_Enter(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
                TxtSBillNo.ForeColor = Color.Black;
            }
        }

        private void TxtSBillNo_Leave(object sender, EventArgs e)
        {
            if (TxtSBillNo.Text.Length == 0)
            {
                TxtSBillNo.Text = "Press F1 For Help";
                TxtSBillNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSBillNo.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SBillNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSBillNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSProcess_Click(object sender, EventArgs e)
        {
            SEmp();
            SLoadGrid();
            SEmp1();
        }

        private void SEmp()
        {
            if (txtSLocationCode.Text == "Press F1 For Help")
            {
                txtSLocationCode.Text = "";
            }
            if (TxtSDebitNoteNo.Text == "Press F1 For Help")
            {
                TxtSDebitNoteNo.Text = "";
            }
            if (TxtSBillNo.Text == "Press F1 For Help")
            {
                TxtSBillNo.Text = "";
            }
            if (TxtSPartyName.Text == "Press F1 For Help")
            {
                TxtSPartyName.Text = "";
            }

        }

        private void SEmp1()
        {
            if (txtSLocationCode.Text == "")
            {
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Help";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            }
            if (TxtSDebitNoteNo.Text == "")
            {
                TxtSDebitNoteNo.ForeColor = Color.Gray;
                TxtSDebitNoteNo.Text = "Press F1 For Help";
                this.TxtSDebitNoteNo.Leave += new System.EventHandler(this.TxtSDebitNoteNo_Leave);
                this.TxtSDebitNoteNo.Enter += new System.EventHandler(this.TxtSDebitNoteNo_Enter);

            }
            if (TxtSBillNo.Text == "")
            {
                TxtSBillNo.ForeColor = Color.Gray;
                TxtSBillNo.Text = "Press F1 For Help";
                this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
                this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
            }
            if (TxtSPartyName.Text == "")
            {
                TxtSPartyName.ForeColor = Color.Gray;
                TxtSPartyName.Text = "Press F1 For Help";
                this.TxtSPartyName.Leave += new System.EventHandler(this.TxtSPartyName_Leave);
                this.TxtSPartyName.Enter += new System.EventHandler(this.TxtSPartyName_Enter);
            }


        }

        private void SEnterLeave()
        {
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Help";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            TxtSDebitNoteNo.ForeColor = Color.Gray;
            TxtSDebitNoteNo.Text = "Press F1 For Help";
            this.TxtSDebitNoteNo.Leave += new System.EventHandler(this.TxtSDebitNoteNo_Leave);
            this.TxtSDebitNoteNo.Enter += new System.EventHandler(this.TxtSDebitNoteNo_Enter);

            TxtSPartyName.ForeColor = Color.Gray;
            TxtSPartyName.Text = "Press F1 For Help";
            this.TxtSPartyName.Leave += new System.EventHandler(this.TxtSPartyName_Leave);
            this.TxtSPartyName.Enter += new System.EventHandler(this.TxtSPartyName_Enter);

            TxtSBillNo.ForeColor = Color.Gray;
            TxtSBillNo.Text = "Press F1 For Help";
            this.TxtSBillNo.Leave += new System.EventHandler(this.TxtSBillNo_Leave);
            this.TxtSBillNo.Enter += new System.EventHandler(this.TxtSBillNo_Enter);
        }

        private void SLoadGrid()
        {
            try
            {
                //GrdSDebitNote.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.SelectNonAccDebitNote(TxtSDebitNoteNo.Text, "BtnSProcess", SW.AccountYear(), TxtFrom.Text, TxtTo.Text,TxtSPartyCode.Text,TxtSBillNo.Text, txtSLocationCode.Text);
                if (dt.Rows.Count > 0)
                {

                    GrdSDebitNote.AutoGenerateColumns = false;
                    GrdSDebitNote.DataSource = dt;
                    SW.SWRowHeaderNo(GrdSDebitNote);

                    /*for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSDebitNote.Rows.Add();
                        GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["DebitNoteNo"].ToString();
                        GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DebitNoteDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                        GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                        GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                       
                    }*/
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

        private void txtGoodsValue_Enter(object sender, EventArgs e)
        {
            txtGoodsValue.SelectAll();
        }

        private void txtServiceValue_Enter(object sender, EventArgs e)
        {
            txtServiceValue.SelectAll();
        }

        private void txtOtherValue_Enter(object sender, EventArgs e)
        {
            txtOtherValue.SelectAll();
        }

        private void txtTaxableValuePer_Enter(object sender, EventArgs e)
        {
            txtTaxableValuePer.SelectAll();
        }

        private void txtProviderPer_Enter(object sender, EventArgs e)
        {
            txtProviderPer.SelectAll();
        }

        private void txtRecipientPer_Enter(object sender, EventArgs e)
        {
            txtRecipientPer.SelectAll();
        }

        private void TxtTDSPer_Enter(object sender, EventArgs e)
        {
            TxtTDSPer.SelectAll();
        }

        private void txtTds30kvalue_Enter(object sender, EventArgs e)
        {
            txtTds30kvalue.SelectAll();
        }
        private void txtTdsAdvance_Enter_1(object sender, EventArgs e)
        {
            txtTdsAdvance.SelectAll();
        }

        private void txttransporter_Enter(object sender, EventArgs e)
        {
            txttransporter.SelectAll();
        }

        private void txtMaterial_Enter(object sender, EventArgs e)
        {
            txtMaterial.SelectAll();
        }

        private void txtServiceTaxAmt_Enter(object sender, EventArgs e)
        {
            txtServiceTaxAmt.SelectAll();
        }

        private void txtOthers_Enter(object sender, EventArgs e)
        {
            txtOthers.SelectAll();
        }

        private void txtReimbursement_Enter(object sender, EventArgs e)
        {
            txtReimbursement.SelectAll();
        }

        private void TxtSupplierCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            }
            if (TxtSupplierCode.Text != "")
            {
                VState = SW.SWGet_Name("State1", "ViwAllvendors", "CustomerCode", TxtSupplierCode.Text);
            }
            StateCode = SW.SWGet_Name("StateCode", "TBl_Location", "LocationCode", TxtLocationCode.Text);
        }

        private void GrpPndDebitNote_Enter(object sender, EventArgs e)
        {

        }

        private void btnnCancel_Click(object sender, EventArgs e)
        {
            GrpPndDebitNote.Hide();
            GrpDebitNote.Show();
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            dtDebitDet.Rows.Clear();
            DataRow DRow;
            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text;
            string strpartyCode = "";
            string strPartyCode1 = "";
            bool PartyExist = false;
            bool PartyQty = false;
            double DiffQtynew = 0, DiffRateNew = 0;


            
            for (int i = 0; i <= GrdPndDebitNote.Rows.Count - 1; i++)
            {

                if (GrdPndDebitNote.Rows[i].Cells[11].Value != null)
                {
                    if (Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[11].Value) > 0)
                    {
                        if ((strpartyCode == "") && (strPartyCode1 == ""))
                        {
                            strpartyCode = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                            strPartyCode1 = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                        }
                        else
                        {
                            strPartyCode1 = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                        }
                        if (strpartyCode != strPartyCode1)
                        {
                            PartyExist = true;
                            break;
                        }

                    }
                }


                DiffQtynew = 0; DiffRateNew = 0;

                //for (int j = 0; j <= GrdPndDebitNote.Rows.Count - 1; j++)
                //{
                    /*if (Convert.ToBoolean(GrdPndDebitNote.Rows[i].Cells[11].Value)==true)
                    {
                        DiffQtynew = DiffQtynew + Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[7].Value);
                        DiffRateNew = DiffRateNew + Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[9].Value);
                        if (DiffQtynew > 0 && DiffRateNew > 0)
                        {
                            MessageBox.Show("Select ant one Rate Difference or Qty Difference", SW.strCompanyName);
                            return;
                        }
                        
                    }*/
       
               // }

                if (DiffQtynew > 0)
                {
                    txtvoucherType.Text = "Qty Difference";
                }
                else if (DiffRateNew > 0)
                {
                    txtvoucherType.Text = "Rate Difference";
                }


            }

            if (PartyExist == false)
            {
                int RowNo = 0;
              
                GrdDebitNote.Rows.Clear();
                dtDebitDet.Rows.Clear();
                GrdDebitNote.Rows.Clear();
                double dblDebitAmount = 0;
                double dblAccAmount = 0;
               
                for (int i = 0; i <= GrdPndDebitNote.Rows.Count - 1; i++)
                {

                    if (GrdPndDebitNote.Rows[i].Cells[11].Value != null)
                    {
                        if (Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[11].Value) > 0)
                        {

                            DRow = dtDebitDet.NewRow();
                           
                            DRow["DebitNoteNo"] = Convert.ToString(com);
                            DRow["PartyCode"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                            DRow["PartyName"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[1].Value);
                            DRow["BillNo"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[2].Value);
                            DRow["BillDate"] = Convert.ToDateTime(GrdPndDebitNote.Rows[i].Cells[3].Value).ToString("dd/MM/yyyy");
                            DRow["BillAmount"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[4].Value);
                            DRow["AdvisedQty"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[5].Value);
                            DRow["ReceivedQty"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[6].Value);
                            DRow["DiffQty"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[7].Value);
                            DRow["Rate"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[8].Value);
                            DRow["RateDiff"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[9].Value);
                            DRow["DebitAmt"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[10].Value);
                            DRow["ChkSelect"] = Convert.ToInt32(GrdPndDebitNote.Rows[i].Cells[11].Value);
                            DRow["VoucherNo"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[12].Value);
                            DRow["GRNNo"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[13].Value);
                            DRow["MaterialCode"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[14].Value);
                            DRow["PONo"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[15].Value);
                            DRow["AccRate"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[16].Value);
                            DRow["AccValue"] = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[17].Value);
                            DRow["SlNo"] = Convert.ToInt32(i + 1);


                           
                            if (Convert.ToBoolean(GrdPndDebitNote.Rows[i].Cells[11].Value) == true)
                            {
                               /* string strMainCode = "";
                                string strSubCode = "";
                                strMainCode = SW.SWGet_Name("MainGroup", "ViwAccountItemDetails", "ItemCode", Convert.ToString(GrdPndDebitNote.Rows[i].Cells[14].Value));
                                strSubCode = SW.SWGet_Name("SubGroup", "ViwAccountItemDetails", "ItemCode", Convert.ToString(GrdPndDebitNote.Rows[i].Cells[14].Value));
                                string strAccCode = "";
                                string strAccName = "";
                                if (strMainCode == "FG")
                                {
                                    strAccCode = SW.SWGet_NameThree("AccCode", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE ACCOUNT");
                                    strAccName = SW.SWGet_NameThree("AccName", "tbl_account", "MainGroupCode", strMainCode, "SubGroupCode", strSubCode, "Acchead", "PURCHASE ACCOUNT");
                                }
                                else
                                {
                                    strAccCode = SW.SWGet_NameTwo("AccCode", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE ACCOUNT");
                                    strAccName = SW.SWGet_NameTwo("AccName", "tbl_account", "MainGroupCode", strMainCode, "Acchead", "PURCHASE ACCOUNT");
                                }
                                */
                                string strAccCode = "";
                                string strAccName = "";
                                if (strAccCode != "")
                                {
                                    txtCode.Text = strAccCode;
                                    txtName.Text = strAccName;
                                }
                                TxtSupplierCode.Text = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                                TxtSupplierName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSupplierCode.Text);
                                /*if (Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value) != "")
                                {
                                    if (Convert.ToString(GrdAccount.Rows[0].Cells[0].Value) == "")
                                    {
                                        GrdAccount.Rows.Clear();
                                        TxtSupplierCode.Text = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value);
                                        TxtSupplierName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSupplierCode.Text);
                                        // GrdAccount.Rows.Clear();
                                        GrdAccount.Rows.Add();
                                        //GrdDebitNote.Rows.Clear();
                                        //  dtDebitDet.Rows.Clear();
                                        GrdAccount.Rows[0].Cells[0].Value = "BY";
                                        GrdAccount.Rows[0].Cells[1].Value = TxtSupplierCode.Text;
                                        GrdAccount.Rows[0].Cells[2].Value = TxtSupplierName.Text;
                                        GrdAccount.Rows[0].Cells[3].Value = "0.00";
                                        GrdAccount.Rows[0].Cells[4].Value = TxtTotalAmount.Text;
                                    }
                                }
                                if(Convert.ToString(GrdPndDebitNote.Rows[i].Cells[12].Value)!="")
                                {
                                    String abc = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[12].Value);
                                    DataTable DM=new DataTable();
                                    DM = BL.SelectNonAccDebitNote(abc, "SelectED", "", "", "", "", "", "");
                                    if (DM.Rows.Count > 0)
                                    {
                                        txtEDDesCode.Text = DM.Rows[0]["EdDesCode"].ToString();
                                        txtEdDesName.Text = DM.Rows[0]["EdDesName"].ToString();
                                        CmbSTType.Text = DM.Rows[0]["StType"].ToString();
                                        txtTaxDesCode.Text = DM.Rows[0]["TaxDesCode"].ToString();
                                        txttaxDescriptionName.Text = DM.Rows[0]["TaxDesName"].ToString();
                                    }
                                }
                                */
                                dtDebitDet.Rows.Add(DRow);

                                GrdDebitNote.Rows.Add();
                                GrdDebitNote.Rows[RowNo].Cells[0].Value = "Against Ref.";
                                GrdDebitNote.Rows[RowNo].Cells[1].Value = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[2].Value);
                                GrdDebitNote.Rows[RowNo].Cells[2].Value = Convert.ToDateTime(GrdPndDebitNote.Rows[i].Cells[3].Value).ToString("dd/MM/yyyy");
                                //GrdDebitNote.Rows[RowNo].Cells[3].Value = Math.Round((Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[7].Value) * Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[8].Value)), 0);
                                //GrdDebitNote.Rows[RowNo].Cells[4].Value = Math.Round((Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[7].Value) * Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[8].Value)), 0);
                                //GrdDebitNote.Rows[RowNo].Cells[6].Value = Math.Round((Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[7].Value) * Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[8].Value)), 0);
                                GrdDebitNote.Rows[RowNo].Cells[3].Value = Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[10].Value);
                                GrdDebitNote.Rows[RowNo].Cells[4].Value = Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[10].Value);
                                GrdDebitNote.Rows[RowNo].Cells[6].Value = Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[10].Value);
                                
                                dblDebitAmount = dblDebitAmount + Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[10].Value);
                                GrdDebitNote.Rows[RowNo].Cells[8].Value = "Credit";
                                GrdDebitNote.Rows[RowNo].Cells[9].Value = Convert.ToString(GrdPndDebitNote.Rows[i].Cells[12].Value);
                                //dblAccAmount = dblAccAmount + Convert.ToDouble(GrdPndDebitNote.Rows[i].Cells[17].Value);
                                GrdDebitNote.Rows[RowNo].Cells[1].ReadOnly = true;
                                GrdDebitNote.Rows[RowNo].Cells[2].ReadOnly = true;
                                GrdDebitNote.Rows[RowNo].Cells[5].ReadOnly = false;
                                //GrdDebitNote.Rows[RowNo].ReadOnly = true;

                                if (TxtLocationCode.Text != "")
                                {
                                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                }
                                if (TxtSupplierCode.Text != "")
                                {
                                    VState = SW.SWGet_Name("State", "ViwAllvendors", "customercode", TxtSupplierCode.Text);
                                }
                                DataTable DtAcc = new DataTable();
                                if (LState == VState)
                                {
                                    DtAcc = BL.GetAccountLedgersAccount(Convert.ToString(GrdPndDebitNote.Rows[i].Cells[14].Value), 0, MdlAuto.StrAccYearNew, StateCode, 0);
                                    if (DtAcc.Rows.Count > 0 && (SW.SWGet_Name("GSTINType", "Tbl_Vendorhd", "PartyCode", Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value)) == "Register"))
                                    {
                                        DRow["Taxcode"] =
                                        DRow["GSTPercentage"] = DtAcc.Rows[0]["Percentage"].ToString();
                                        DRow["AccCode1"] =
                                        DRow["AccCode2"] =
                                        DRow["AccCode3"] = "";
                                        GrdDebitNote.Rows[RowNo].Cells["GstPercentage"].Value = DtAcc.Rows[0]["Percentage"].ToString();
                                        GrdDebitNote.Rows[RowNo].Cells["TaxCode"].Value = DtAcc.Rows[0]["Taxcode"].ToString();
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode1"].Value = DtAcc.Rows[0]["CGSTCode"].ToString();
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode2"].Value = DtAcc.Rows[0]["SGSTCode"].ToString();
                                    }
                                    else
                                    {
                                        DRow["Taxcode"] = "";
                                        DRow["GSTPercentage"] = "0";
                                        DRow["AccCode1"] = "";
                                        DRow["AccCode2"] = "";
                                        DRow["AccCode3"] = "";
                                        GrdDebitNote.Rows[RowNo].Cells["GstPercentage"].Value = "0";
                                        GrdDebitNote.Rows[RowNo].Cells["TaxCode"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode1"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode2"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode3"].Value = "";
                                    }
                                }
                                else
                                {
                                    DtAcc = BL.GetAccountLedgersAccount(Convert.ToString(GrdPndDebitNote.Rows[i].Cells[14].Value), 1, MdlAuto.StrAccYearNew, StateCode, 0);
                                    if (DtAcc.Rows.Count > 0 && (SW.SWGet_Name("GSTINType", "Tbl_Vendorhd", "PartyCode", Convert.ToString(GrdPndDebitNote.Rows[i].Cells[0].Value)) == "Register"))
                                    {
                                        DRow["Taxcode"] = DtAcc.Rows[0]["Taxcode"].ToString();
                                        DRow["GSTPercentage"] = DtAcc.Rows[0]["Percentage"].ToString();
                                        DRow["AccCode1"] = "";
                                        DRow["AccCode2"] = "";
                                        DRow["AccCode3"] = DtAcc.Rows[0]["IGSTCode"].ToString(); ;

                                        GrdDebitNote.Rows[RowNo].Cells["GstPercentage"].Value = DtAcc.Rows[0]["Percentage"].ToString();
                                        GrdDebitNote.Rows[RowNo].Cells["TaxCode"].Value = DtAcc.Rows[0]["Taxcode"].ToString();
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode1"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode2"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode3"].Value = DtAcc.Rows[0]["IGSTCode"].ToString();
                                    }
                                    else
                                    {
                                        DRow["Taxcode"] = "";
                                        DRow["GSTPercentage"] = "0";
                                        DRow["AccCode1"] = "";
                                        DRow["AccCode2"] = "";
                                        DRow["AccCode3"] = "";
                                        GrdDebitNote.Rows[RowNo].Cells["GstPercentage"].Value = "0";
                                        GrdDebitNote.Rows[RowNo].Cells["TaxCode"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode1"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode2"].Value = "";
                                        GrdDebitNote.Rows[RowNo].Cells["AccCode3"].Value = "";
                                    }
                                }                            

                                
                                RowNo = RowNo + 1;


                            }


                            
                        }
                    }

                }
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                TxtTotalAmount.Text = STCOM.STRndFormatNo(dblDebitAmount, 0).ToString();
                txtGoodsValue.Text = dblAccAmount.ToString();
                 
                GrdAccount.Rows[0].Cells[3].Value = dblDebitAmount.ToString();
                GrpPndDebitNote.Hide();
                GrpDebitNote.Show();
                Digit();
                CalculateNetTotal();
                SubTotal();
            }
            else
            {
                MessageBox.Show("Select Same Party");
            }
        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdDebitNote_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            if (chktcs.Checked == false)
            {

                e.ThrowException = false;
            }
        }

        private void txtEdDesName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtTaxDesCode.Clear();
                    TxtSTPer.Text = "0.00";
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

        private void txtEdDesName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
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

        private void txtEdDesName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txttaxDescriptionName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r" && e.KeyChar != (int)Keys.Back)
                {
                    //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                if (e.KeyChar == (int)Keys.Back)
                {
                    txtTaxDesCode.Clear();
                    TxtSTPer.Text = "0.00";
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

        private void txttaxDescriptionName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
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

        private void txttaxDescriptionName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CalculateNetTotal()
        {
            Double NetAmt = 0.00, TotTax;
            if (StrAction != "View")
            {
                Digit();
                txtServiceValue.Text = txtServiceTaxAmt.Text;
                dt = BL.SelectPurDetails(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (txtServiceValue.Text != "")
                {
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                        {
                            txtTaxableValuePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                            txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtTaxableValuePer.Text = "0.00";
                            txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text)).ToString();
                        }
                        if (dt.Rows[0]["Provider"].ToString() != "")
                        {
                            txtProviderPer.Text = Convert.ToDouble(dt.Rows[0]["Provider"].ToString()).ToString();
                            txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtProviderPer.Text = "0.00";
                            txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                        }
                        if (dt.Rows[0]["Receipent"].ToString() != "")
                        {
                            txtRecipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                            txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                        }
                        else
                        {
                            txtRecipientPer.Text = "0.00";
                            txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                        }

                    }
                }

                if (Convert.ToDouble(txtGoodsValue.Text) > 0)
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    ////////////

                    


                    if (txtEdTaxPer.Text != "0.00")
                    {
                        float SerTaxper = float.Parse(txtEdTaxPer.Text);
                        Double SerTaxAmt = SerTaxper * ((Convert.ToDouble(txtGoodsValue.Text)) / 100);
                        TxtEdAmount.Text = STCOM.STRndFormatNo(SerTaxAmt, 0).ToString();
                    }

                    if (TxtCessPer.Text != "0.00")
                    {
                        float Cessper = float.Parse(TxtCessPer.Text);
                        Double CessAmt = Cessper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                        TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 0).ToString();
                    }

                    if (TxtShCessPer.Text != "0.00")
                    {
                        float SHper = float.Parse(TxtShCessPer.Text);
                        Double ShAmt = SHper * ((Convert.ToDouble(TxtEdAmount.Text)) / 100);
                        TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 0).ToString();
                    }



                     
                    float TaxPer = float.Parse(TxtSTPer.Text);
                    Double TaxAmt = 0;

                    if (ChkServiceValue.Checked == true)
                    {
                        TaxAmt = TaxPer * ((Convert.ToDouble(txtServiceValue.Text)) / 100);
                        TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                    }
                    else
                    {
                        if (ChkEdIncluded.Checked == true)
                        {
                            TaxAmt = TaxPer * ((Convert.ToDouble(txtGoodsValue.Text)) / 100);
                        }
                        else
                        {
                            TaxAmt = TaxPer * ((Convert.ToDouble(TxtTotalAmount.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text)) / 100);
                        }
                        TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
                    }
                    
                
                    NetAmt = (Convert.ToDouble(TxtTotalAmount.Text) +  Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(txtOthers.Text) +  Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                    txtTotalValue.Text = NetAmt.ToString();
              
                     
                }
            }
        }

        private void linkbtnED_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                txtEdDesName.Clear();
                txtEDDesCode.Clear();
                txtEdTaxPer.Text = "0.00";
                TxtEdAmount.Text = "0.00";
                TxtCessPer.Text = "0.00";
                TxtCessAmt.Text = "0.00";
                TxtShCessPer.Text = "0.00";
                TxtShCessAmt.Text = "0.00";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void linkbtnSalesTax_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                CmbSTType.SelectedIndex = -1;
                txttaxDescriptionName.Clear();
                txtTaxDesCode.Clear();
                TxtSTPer.Text = "0.00";
                TxtSTAmt.Text = "0.00";
                CmbBillType.SelectedIndex = -1;
                TxtFormRecvDt.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkFormReceived_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkFormReceived.Checked == true)
                {
                    LblFormRecvDate.Visible = true;
                    TxtFormRecvDt.Visible = true;
                    DTP5.Visible = true;
                    DTP5.BringToFront();
                    TxtFormRecvDt.Tag = "D Form Received Date";
                }
                else
                {
                    LblFormRecvDate.Visible = false;
                    TxtFormRecvDt.Visible = false;
                    DTP5.Visible = false;
                    TxtFormRecvDt.Tag = "";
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

        private void ChkRndED_Click(object sender, EventArgs e)
        {
            try
            {
                
                if (ChkRndED.Checked == true)
                {
                    TxtEdAmount.Text = SW.STRndFormatNo(Convert.ToDouble(TxtEdAmount.Text), 0).ToString();
                    TxtCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtCessAmt.Text), 0).ToString();
                    TxtShCessAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtShCessAmt.Text), 0).ToString();
                    TxtSTAmt.Text = SW.STRndFormatNo(Convert.ToDouble(TxtSTAmt.Text), 0).ToString();
                  }
                else
                {
                    // GridCalculate();
                    CalculateNetTotal();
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

        private void ChkRoundTax_Click(object sender, EventArgs e)
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double TaxAmt, TaxTot;
                 TaxAmt = Convert.ToDouble(TxtSTAmt.Text);
                if (ChkRoundTax.Checked == true)
                {
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 0).ToString();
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

        private void ChkServiceValue_CheckedChanged(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
        }


        private void ClearData()
        { 
            txtEDDesCode.Clear(); 
            txtEdDesName.Clear();
            txtEdAccCode.Clear();
            txtEdAccName.Clear();
            txtCessAccName.Clear();
            txtCessAccName.Clear();
            txtShCessAccCode.Clear();
            txtShCessAccName.Clear();
            txtEdTaxPer.Text="0.0";
            TxtEdAmount.Text="0.0"; 
            TxtCessPer.Text="0.0";
            TxtCessAmt.Text="0.0"; 
            TxtShCessPer.Text="0.0";
            TxtShCessAmt.Text="0.0";
            txtCVDPer.Text="0.0";
            txtCVDAmount.Text="0.0";
            txtAdditionalDuty.Text = "0.0"; txtServiceValue.Text = "0.0";
            txtTaxDesCode.Clear(); txtGoodsValue.Text = "0.0";
            txttaxDescriptionName.Clear();
            txtTaxAccCode.Clear(); txtTaxAccName.Clear();
            CmbSTType.Text = ""; TxtSTPer.Text = "0.0";
            TxtSTAmt.Text = "0.0"; TxtFormRecvDt.Clear();
            CmbBillType.Text = ""; TxtTotalAmount.Text = "0.0";
            txtTaxableValue.Text = "0.0";
            txtTaxableValuePer.Text = "0.0";
            txtProviderPer.Text = "0.0"; txtProviderValue.Text = "0.0";
            txtRecipientPer.Text = "0.0"; txtRecipientValue.Text = "0.0";
            cmbSeriveType.Text = ""; txtServiceTaxApplicable.Text = "";
            dtDebitDet.Rows.Clear(); 
        }

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Digit();
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdAccount.Columns[e.ColumnIndex].Selected = false;
                            GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "T" || coval == "T " || coval == "t " || coval == "t" || coval == "TO" || coval == "to")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                if (e.RowIndex == 1)
                                {
                                    int intRowNo = e.RowIndex;

                                    if (chkEdEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }

                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = TxtEdAmount.Text;

                                            if (txtCessAccCode.Text != "")
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtCessAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = TxtCessAmt.Text;
                                            }

                                            if (txtShCessAccCode.Text != "")
                                            {
                                                GrdAccount.Rows.Add();
                                                intRowNo = intRowNo + 1;
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtShCessAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtShCessAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = TxtShCessAmt.Text;
                                            }

                                        }
                                        else if (Convert.ToDouble(txtCVDPer.Text) > 0 && Convert.ToDouble(txtCVDAmount.Text) > 0)
                                        {
                                            if (intRowNo != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();
                                            }
                                            GrdAccount.Rows[intRowNo].Cells[1].Value = txtEdAccCode.Text;
                                            GrdAccount.Rows[intRowNo].Cells[2].Value = txtEdAccName.Text;
                                            GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                            GrdAccount.Rows[intRowNo].Cells[4].Value = Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text);


                                        }
                                    }


                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        if (Convert.ToDouble(TxtSTPer.Text) > 0 && Convert.ToDouble(TxtSTAmt.Text) > 0)
                                        {
                                            if ((Convert.ToDouble(txtCVDAmount.Text) > 0 && Convert.ToDouble(txtAdditionalDuty.Text) > 0))
                                            {
                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    intRowNo = intRowNo + 1;
                                                }

                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = TxtSTAmt.Text;


                                            }
                                            else if ((Convert.ToDouble(txtEdTaxPer.Text) > 0 && Convert.ToDouble(TxtEdAmount.Text) > 0))
                                            {
                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    intRowNo = intRowNo + 1;
                                                }
                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = TxtSTAmt.Text;

                                            }
                                            else
                                            {

                                                if (intRowNo != e.RowIndex)
                                                {
                                                    GrdAccount.Rows.Add();
                                                    intRowNo = intRowNo + 1;
                                                }

                                                GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                                GrdAccount.Rows[intRowNo].Cells[1].Value = txtTaxAccCode.Text;
                                                GrdAccount.Rows[intRowNo].Cells[2].Value = txtTaxAccName.Text;
                                                GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                                GrdAccount.Rows[intRowNo].Cells[4].Value = TxtSTAmt.Text;


                                            }
                                        }
                                    }


                                    double dblgrandtotal = 0,dblBillValue=0;
                                    dblgrandtotal = Convert.ToDouble(txtTotalValue.Text) ;

                                    #region OldCode
                                    /*
                                    if (chkEdEligible.Checked == false)
                                    {
                                        dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text);
                                    }
                             
                                    if (chkSaleTaxEligible.Checked == false)
                                    {
                                        dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                    }
                                    if (ChkEdIncluded.Checked == true)
                                    {
                                        dblgrandtotal = dblgrandtotal - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                                    }

                                    * */
                                    #endregion


                                    if (chkEdEligible.Checked == true)
                                    {
                                        dblgrandtotal = dblgrandtotal -(Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                                    }
                                    //else
                                    //{
                                    //    dblgrandtotal = Convert.ToDouble(TxtTotalAmount.Text) + Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text);
                                    //}

                                    if (chkSaleTaxEligible.Checked == true)
                                    {
                                        dblgrandtotal = dblgrandtotal - Convert.ToDouble(TxtSTAmt.Text);
                                    }
                                    //else
                                    //{
                                    //    dblgrandtotal = dblgrandtotal + Convert.ToDouble(TxtSTAmt.Text);
                                    //}

                                    //if (ChkEdIncluded.Checked == true)
                                    //{
                                    //    dblgrandtotal = dblgrandtotal + (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                                    //}
                                    //else
                                    //{
                                    //    dblgrandtotal = dblgrandtotal - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(txtCVDAmount.Text) + Convert.ToDouble(txtAdditionalDuty.Text));
                                    // }
                                
                                    BillValue = Convert.ToDouble(txtTotalValue.Text);
                                    if (ChkEdIncluded.Checked == true)
                                    {
                                        BillValue = BillValue - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                                        dblgrandtotal = dblgrandtotal - (Convert.ToDouble(TxtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text));
                                    }

                                    int intCount = 0;

                                    var Results = from row in DtAccountDet.AsEnumerable()
                                                  select row;

                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    intCount = intRowNo;
                                    if (Found.Rows.Count > 0)
                                    {
                                        var newSort = from row in DtAccountDet.AsEnumerable()
                                                      group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName"), MainGroup = row.Field<string>("MainGroup") } into grp
                                                      select new
                                                      {
                                                          AccCode = grp.Key.AccCode,
                                                          AccName = grp.Key.AccName,
                                                          MainGroup = grp.Key.MainGroup,
                                                          Value = grp.Sum(r => r.Field<double>("Value"))
                                                      };
                                        foreach (var Account in newSort)
                                        {
                                            if (intCount != e.RowIndex)
                                            {
                                                GrdAccount.Rows.Add();

                                            }
                                            GrdAccount.Rows[intCount].Cells[0].Value = "TO";
                                            GrdAccount.Rows[intCount].Cells[1].Value = Account.AccCode;
                                            GrdAccount.Rows[intCount].Cells[2].Value = Account.AccName;
                                            GrdAccount.Rows[intCount].Cells[3].Value = "0";
                                            GrdAccount.Rows[intCount].Cells[4].Value = Math.Round(Account.Value, 2);

                                            BillValue = BillValue + Math.Round(Account.Value, 2);

                                            intCount = intCount + 1;
                                        }
                                    }

                                    GrdAccount.Rows.Add();
                                    if (intRowNo == intCount)
                                    {
                                        intRowNo = intRowNo + 1;
                                    }
                                    else
                                    {
                                        intRowNo = intCount;
                                    }

                                    GrdAccount.Rows[intRowNo].Cells[e.ColumnIndex].Value = "TO";
                                    GrdAccount.Rows[intRowNo].Cells[1].Value = txtCode.Text;
                                    GrdAccount.Rows[intRowNo].Cells[2].Value = txtName.Text;
                                    GrdAccount.Rows[intRowNo].Cells[3].Value = "0.00";
                                    GrdAccount.Rows[intRowNo].Cells[4].Value = dblgrandtotal.ToString();


                                    if (Convert.ToDouble(BillValue)>0)
                                    {
                                        GrdAccount.Rows[0].Cells[3].Value = BillValue.ToString();
                                    }
                                    
                                    for (int i=0;i<GrdAccount.Rows.Count-1;i++)
                                    {
                                        if (string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[i].Cells[1].Value)) && string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[i].Cells[2].Value)) )
                                        {
                                            GrdAccount.Rows.Remove(GrdAccount.Rows[i]);
                                        }
                                    }

                                }
                            }

                            //else
                            //{
                            //    MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                            //    GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            //}
                        }
                    }


                    if (e.ColumnIndex == 4 &&  Convert.ToDouble(GrdAccount.Rows[e.RowIndex].Cells[4].Value)>0 )
                    {
                        DataTable dts = new DataTable();
                        dts = BL.SelectPurDetails(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (dts.Rows.Count > 0)
                        {
                            PnlCostCenter.Visible = true;
                            PnlCostCenter.BringToFront();
                            PnlCostCenter.Height = 378;
                            txtAccCode.Text = GrdAccount.CurrentRow.Cells[1].Value.ToString();
                            GrdCostCenter.Rows.Clear();
                            txtCostAmount.Text = GrdAccount.CurrentRow.Cells[4].Value.ToString();
                            GrdCostCenter.Rows.Clear();
                            int intCount = DtCost.Rows.Count;
                            int intRow = 0;
                            if (DtCost.Rows.Count > 0)
                            {
                                for (int i = 0; i <= intCount - 1; i++)
                                {
                                    if (DtCost.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString())
                                    {
                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[intRow].Cells[0].Value = DtCost.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCost.Rows[i]["LocationCode"].ToString());
                                        GrdCostCenter.Rows[intRow].Cells[2].Value = DtCost.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[3].Value = DtCost.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[4].Value = DtCost.Rows[i]["Amount"].ToString();

                                        intRow++;
                                    }
                                }
                            }
                            
                            if (intRow==0)
                            {
                                dt = BL.SelectPurDetails("", "AllCostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", "", "");
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {

                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                    }
                                }

                            }
                        }
                    }



                }
                int count = 0;
                count = GrdAccount.Rows.Count;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            PnlCostCenter.Height = 328;
            PnlCostCenter.Visible = false;
        }

        private void btnCostSave_Click(object sender, EventArgs e)
        {
            try
            {
                int intCount = DtCost.Rows.Count;
                intCount = GrdCostCenter.Rows.Count;

                double Amount = 0;


                for (int i = 0; i < intCount - 1; i++)
                {
                    if (GrdCostCenter.Rows[i].Cells[4].Value != null)
                    {
                        Amount = Amount + Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                    }
                }

                if (Convert.ToDouble(txtCostAmount.Text)- Convert.ToDouble(Amount)==0.0) 
                {
                    intCount = DtCost.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtCost.Rows[intCount - 1][1].ToString() == txtAccCode.Text)
                            {
                                DtCost.Rows.Remove(DtCost.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    intCount = GrdCostCenter.Rows.Count;
                    DataRow drRow;
                    for (int i = 0; i < intCount - 1; i++)
                    {
                        if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "")
                        {
                            drRow = DtCost.NewRow();
                            drRow["DebitNoteNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text;
                            drRow["AccCode"] = txtAccCode.Text;
                            drRow["LocationCode"] = GrdCostCenter.Rows[i].Cells[0].Value.ToString();
                            drRow["CostCenterCode"] = GrdCostCenter.Rows[i].Cells[2].Value.ToString();
                            drRow["CostCenterName"] = GrdCostCenter.Rows[i].Cells[3].Value.ToString();
                            drRow["Amount"] = GrdCostCenter.Rows[i].Cells[4].Value.ToString();
                            drRow["RowNo"] = GrdAccount.CurrentRow.Index.ToString();
                            drRow["SlNo"] = i + 1;

                            DtCost.Rows.Add(drRow);

                        }
                    }
                    PnlCostCenter.Height = 328;
                    PnlCostCenter.Visible = false;

                }
                else
                {
                    MessageBox.Show("Cost Center Amount Mismatch");
                    return;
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

        private void GrdCostCenter_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Double _GridAmount, _TotalAmt;
                _TotalAmt = 0;
                for (int i = 0; i < GrdCostCenter.RowCount - 1; i++)
                {
                    _GridAmount = Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotCostCenter.Text = (_TotalAmt.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCenter_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCenter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private bool InnerGridChk()
        {
            bool ChkQty = true;
           
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                string AccCode=Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                double Amount=Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);
                
                int intCount = DtCost.Rows.Count;
                double totalamount = 0;
                
                DataTable dts = new DataTable();
                dts = BL.SelectPurDetails(AccCode, "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (dts.Rows.Count > 0)
                {
                    while (intCount > 0)
                    {
                        if (DtCost.Rows[intCount - 1][1].ToString() == AccCode)
                        {
                            totalamount = totalamount + Convert.ToDouble(DtCost.Rows[intCount - 1]["Amount"]);
                        }

                        intCount -= 1;
                    }
                    if (Math.Round(Amount, 2) != Math.Round(totalamount, 2))
                    {
                        ChkQty = false;
                        MessageBox.Show("Cost Center Amount Not Matched", SW.strCompanyName);
                        goto EndSt;
                    }
                    else
                    {
                        ChkQty = true;
                    }
                }

                }
           EndSt:        
           return ChkQty;  
        }

        private void txtEDDesCode_TextChanged(object sender, EventArgs e)
        {
            if (txtEDDesCode.Text != "")
            {
                dt = BL.SelectPurDetails(txtEDDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (FrmView.listvar == "P00014")
                    {
                        txtCVDPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                        txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                        txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                    }
                    else
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdTaxPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtEdAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtEdAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtCessAccCode.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtCessAccName.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtShCessAccCode.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtShCessAccName.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                    }
                    CalculateNetTotal();
                }
            }
        }

        private void txtTaxDesCode_TextChanged(object sender, EventArgs e)
        {
            if (txtTaxDesCode.Text != "")
            {
                dt = BL.SelectPurDetails(txtTaxDesCode.Text, "ExciseTaxValue", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["SPercentage1"].ToString() != "")
                    {
                        TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                        txtTaxAccCode.Text = dt.Rows[0]["AccCode1"].ToString();
                        txtTaxAccName.Text = dt.Rows[0]["SDescription1"].ToString();
                    }
                    CalculateNetTotal();
                }
            }
        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = true;
            string Credit = VoucherNo;
            TxtDebitNoteNo.Text = Credit.ToString().Substring(6);
            TxtDebitNoteDate.Text = Convert.ToDateTime(SW.SWGet_Name("DebitNoteDate", "Tbl_DebitNoteHt", "DebitNoteNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayDtTable(VoucherNo, "SelectDt");
            DisplayAccountDtTable(VoucherNo, "SelectAccountDt");
            DisplayPendingDetails(VoucherNo, "PendingDetails");
            DisplayCostCenter(VoucherNo, "SelectCostDt");
            AccountTotalCal();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void TxtRemarks_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        }

        private void TxtRemarks_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void TxtRemarks_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "DebitNoteLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtRemarks.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdAccount.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GrdAccount.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "DebitNoteLastLedger", Acccode);
                        if (Dt.Rows.Count > 0)
                        {
                            TxtRemarks.Text = Dt.Rows[0]["Narration"].ToString();
                        }
                        else
                        {
                            TxtRemarks.Text = "";
                        }
                    }
                    else
                    {
                        TxtRemarks.Text = "";
                    }
                }
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlDebitNote, e);
            base.OnKeyDown(e);

        }

        private void GrdDebitNote_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            if (chktcs.Checked == false)
            {

                if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[0].Value)))
                {
                    if (Convert.ToString(GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[1].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[2].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[3].ReadOnly = false;
                        //GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[4].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[4].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[6].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[7].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[8].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[9].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[10].ReadOnly = false;
                    }
                    else
                    {
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[1].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[2].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[3].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[4].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[6].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[7].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[8].ReadOnly = false;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[9].ReadOnly = true;
                        GrdDebitNote.Rows[GrdDebitNote.CurrentRow.Index].Cells[10].ReadOnly = false;
                    }
                }
            }
            
        }

        private void CheckDate(string Date)
        {
            if (chktcs.Checked == false)
            {
                DateTime CreditDate = Convert.ToDateTime(Date);
                if (CreditDate >= Convert.ToDateTime("01/07/2017"))
                {
                    groupBox1.Visible = false;
                    GrpTds.Visible = false;
                    groupBox2.Visible = false;
                    GrdDebitNote.Columns["GstPercentage"].Visible = true;
                    GrdDebitNote.Columns["CGST"].Visible = true;
                    GrdDebitNote.Columns["SGST"].Visible = true;
                    GrdDebitNote.Columns["IGST"].Visible = true;
                    GrdDebitNote.Columns["TaxCode"].Visible = false;
                    GrdDebitNote.Columns["AccCode1"].Visible = false;
                    GrdDebitNote.Columns["AccCode2"].Visible = false;
                    GrdDebitNote.Columns["AccCode3"].Visible = false;
                }
                else
                {
                    groupBox1.Visible = true;
                    GrpTds.Visible = true;
                    groupBox2.Visible = true;
                    GrdDebitNote.Columns["GstPercentage"].Visible = false;
                    GrdDebitNote.Columns["CGST"].Visible = false;
                    GrdDebitNote.Columns["SGST"].Visible = false;
                    GrdDebitNote.Columns["IGST"].Visible = false;
                    GrdDebitNote.Columns["TaxCode"].Visible = false;
                    GrdDebitNote.Columns["AccCode1"].Visible = false;
                    GrdDebitNote.Columns["AccCode2"].Visible = false;
                    GrdDebitNote.Columns["AccCode3"].Visible = false;
                }
            }
        }

        private void CmbPartyType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbPartyType.Text == "Customer")
            {
                if (cmbRef.Text == "New Ref")
                {
                    BtnProcess.Visible = false;
                    GrpINvoice.Visible = false;
                    GrdDebitNote.ReadOnly = false;
                    btnPending.Visible = false;
                }
                else
                {
                    btnPending.Visible = false;
                    GrpINvoice.Visible = true;

                    label36.Visible = true;
                    TxtInvoiceFrom.Visible = true;
                    DTPINV.Visible = true;
                    label25.Visible = true;
                    label35.Visible = true;
                    TxtInvoiceTo.Visible = true;
                    DTPINTO.Visible = true;
                    label38.Visible = true;
                    TxtSItemCode.Visible = true;
                    label39.Visible = false;
                    BtnProcess.Visible = true;
                }
                


            }
            else
            {
                 btnPending.Visible = true;
                 GrpINvoice.Visible = false;

                 label36.Visible = false;
                 TxtInvoiceFrom.Visible = false;
                 DTPINV.Visible = false;
                 label25.Visible = false;
                 label35.Visible = false;
                 TxtInvoiceTo.Visible = false;
                 DTPINTO.Visible = false;
                 label38.Visible = false;
                 TxtSItemCode.Visible = false;
                 label39.Visible = false;
                 BtnProcess.Visible = false;
                    label41.Visible = false;
                TxtFromInvNo.Visible = false;
                label44.Visible = false;
                TxtToInvNo.Visible = false;
                LblRate.Visible = false;
                TxtNewRate.Visible = false;
                LblPercentage.Visible = false;
                TxtDbtTax.Visible = false;
                TxttaxCode.Visible = false;

            }
        }

        private void GridInvoice_DoubleClick(object sender, EventArgs e)
        {
            
                if (GridInvoice.ColSel == 1)
                {
                    if (CmbType.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("select the type", SW.strCompanyName);
                        CmbType.Focus();
                        return;
                    }
                }
            
        }

        private void GridInvoice_EnterCell(object sender, EventArgs e)
        {
          

                if (GridInvoice.Rows.Count > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                int j = GridInvoice.RowSel;
            
        }

        private void GridInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridInvoice.ColSel == 1)
                    {
                        if (CmbType.Text != "")
                        {
                            Callsearch("Invoice");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("select the type", SW.strCompanyName);
                            CmbType.Focus();
                            return;
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GridInvoice.Rows.Count > 1)
                    {
                        SW.C1RowDelete(GridInvoice);
                        SW.SWRowHeaderNocomp(GridInvoice);
                    }
                }

                if (CmbType.Text == "Many")
                {
                    if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(GridInvoice);
                        SW.SWRowHeaderNocomp(GridInvoice);
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(GridInvoice, GridInvoice.Cols.Count, 13);
                    }
                }
            
        }

        private void GridInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
           

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GridInvoice.ColSel == 1)
                    {
                        if (CmbType.Text != "")
                        {
                            Callsearch("Invoice");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("select the type", SW.strCompanyName);
                            CmbType.Focus();
                            return;
                        }
                    }
                }
            
        }

        private void CalTotal()
        {
            try
            {
                if (chktcs.Checked == false)
                {
                    Stringcheck();
                    TxtSubTot.Clear();

                    Double _Qty, _AmorQty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
                    _SerTaxper, _SerTaxAmt = 0.00, _PFPer = 0.00, __ForwardingAmtPer = 0.00, _PFAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00, _TotTaxAmt = 0.00;
                    _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
                    Double OverTaxAmt = 0.00, OverPackAmt = 0.00, CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt = 0.00, DisAmount = 0.00;
                    Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
                    _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
                    Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00;

                    //for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                    //{
                    int Currrow1 = GridInvoice.Row;
                    DataTable DS = new DataTable();
                    DS = BL.SettingData("fill", "", "", "", "", "", "", "");
                    int row = DS.Rows.Count;
                    if (row > 0)
                    {

                        if (Convert.ToString(DS.Rows[0]["HundiGrnApplicaple"]) == "No")
                        {
                            //if (Convert.ToString(GridInvoice[Currrow1 + 1, 6]) == "")
                            //{
                            //    GridInvoice[Currrow1 + 1, 6] = "0";

                            //    _Qty = Convert.ToDouble(GridInvoice[Currrow1 + 1, 6]);
                            //}
                            //else
                            //{

                                _Qty = Convert.ToDouble(GridInvoice[Currrow1, 6]);
                           // }
                        }
                        else
                        {
                            //if (Convert.ToString(GridInvoice[Currrow1 + 1, 6]) == "")
                            //{
                            //    GridInvoice[Currrow1 + 1, 6] = "0";
                            //    _Qty = Convert.ToDouble(GridInvoice[Currrow1 + 1, 22]);
                            //}
                            //else
                            //{
                                _Qty = Convert.ToDouble(GridInvoice[Currrow1, 6]);
                           // }
                        }

                        _Rate = Convert.ToDouble(GridInvoice[Currrow1, 9]);
                        _Amount = Convert.ToDouble(_Qty * _Rate);

                    }
                    else
                    {
                        _Qty = Convert.ToDouble(GridInvoice[Currrow1, 22]);
                        _Rate = Convert.ToDouble(GridInvoice[Currrow1, 9]);
                        _Amount = Convert.ToDouble(_Qty * _Rate);
                    }

                    GridInvoice[Currrow1, 10] = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GridInvoice[Currrow1, 10]);
                    _TotAmt = _TotAmt + _GridAmount;

                    if (Convert.ToString(GridInvoice[Currrow1 , 11]) != null || Convert.ToString(GridInvoice[Currrow1, 11]) != "")
                    {
                        _EdPer = Convert.ToDouble(GridInvoice[Currrow1, 11]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            GridInvoice[Currrow1, 11] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST = Math.Round(Convert.ToDouble(GridInvoice[Currrow1, 11]) / 2, 2);
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                // GST1 = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 26]),2);
                                GST1 = Math.Round(Convert.ToDouble(GridInvoice[Currrow1, 11]), 2);
                            }
                            //_EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            _EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) / 100);
                            GridInvoice[Currrow1, 12] = _EdAmt.ToString("0.00");
                        }
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = 0.00;
                    }


                    GridInvoice[Currrow1, 12] = GST.ToString("0.00");
                    GridInvoice[Currrow1, 14] = GST.ToString("0.00");
                    GridInvoice[Currrow1, 16] = GST1.ToString("0.00");
                    GridInvoice[Currrow1, 13] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
                    GridInvoice[Currrow1, 15] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
                    GridInvoice[Currrow1, 17] = Math.Round(((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
                    CGST = Math.Round(CGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
                    SGST = Math.Round(SGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
                    IGST = Math.Round(IGST + ((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
                    UTGST = 0.00;
                    _TotTaxAmt = _Amount + CGST + SGST + IGST + UTGST;
                    GridInvoice[Currrow1, 23] = _TotTaxAmt.ToString("0.00");
                    TxtSubTot.Text = _TotAmt.ToString();
                    //}

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }
        //private void CalTotal()
        //{
        //    try
        //    {

        //        Double _Qty, _AmorQty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
        //        _SerTaxper, _SerTaxAmt = 0.00, _PFPer = 0.00, __ForwardingAmtPer = 0.00, _PFAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00, _TotTaxAmt = 0.00, _Totsubamount = 0.00,_SubAmount=0.00,_subGridAmount=0.00;
        //        _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
        //        Double OverTaxAmt = 0.00, OverPackAmt = 0.00, CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt = 0.00, DisAmount = 0.00;
        //        Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
        //        _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
        //        Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00;

        //        for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
        //        {
        //            //int Currrow1 = GridInvoice.Row + 1;
        //            DataTable DS = new DataTable();
        //            DS = BL.SettingData("fill", "", "", "", "", "", "", "");
        //            int row = DS.Rows.Count;
        //            if (row > 0)
        //            {

        //                if (Convert.ToString(DS.Rows[0]["HundiGrnApplicaple"]) == "No")
        //                {
        //                    if (Convert.ToString(GridInvoice[i + 1, 6]) == "")
        //                    {
        //                        GridInvoice[i + 1, 6] = "0";

        //                        _Qty = Convert.ToDouble(GridInvoice[i + 1, 6]);
        //                    }
        //                    else
        //                    {

        //                        _Qty = Convert.ToDouble(GridInvoice[i + 1, 6]);
        //                    }
        //                }
        //                else
        //                {
        //                    if (Convert.ToString(GridInvoice[i + 1, 6]) == "")
        //                    {
        //                        GridInvoice[i + 1, 6] = "0";
        //                        _Qty = Convert.ToDouble(GridInvoice[i + 1, 22]);
        //                    }
        //                    else
        //                    {
        //                        _Qty = Convert.ToDouble(GridInvoice[i + 1, 6]);
        //                    }
        //                }

        //                _Rate = Convert.ToDouble(GridInvoice[i + 1, 9]);
        //                _Amount = Convert.ToDouble(_Qty * _Rate);

        //            }
        //            else
        //            {
        //                _Qty = Convert.ToDouble(GridInvoice[i + 1, 22]);
        //                _Rate = Convert.ToDouble(GridInvoice[i + 1, 9]);
        //                _Amount = Convert.ToDouble(_Qty * _Rate);
        //            }

        //            GridInvoice[i + 1, 10] = Convert.ToDouble(_Amount);
        //            _GridAmount = Convert.ToDouble(GridInvoice[i + 1, 10]);
        //            _TotAmt = _TotAmt + _GridAmount;

        //            if (Convert.ToString(GridInvoice[i + 1, 11]) != null || Convert.ToString(GridInvoice[i + 1, 11]) != "")
        //            {
        //                _EdPer = Convert.ToDouble(GridInvoice[i + 1, 11]);
        //                if (_EdPer > 100)
        //                {
        //                    MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
        //                    GridInvoice[i + 1, 11] = "0.00";
        //                }
        //                else
        //                {
        //                    if (LState == VState)
        //                    {
        //                        GST = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 11]) / 2, 2);
        //                        GST1 = 0.00;
        //                    }
        //                    else
        //                    {
        //                        GST = 0.00;
        //                        // GST1 = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 26]),2);
        //                        GST1 = Math.Round(Convert.ToDouble(GridInvoice[i + 1, 11]), 2);
        //                    }
        //                    //_EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
        //                    _EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) / 100);
        //                    GridInvoice[i + 1, 12] = _EdAmt.ToString("0.00");
        //                }
        //            }
        //            else
        //            {
        //                GST = 0.00;
        //                GST1 = 0.00;
        //            }

        //            GridInvoice[i + 1, 12] = GST.ToString("0.00");
        //            GridInvoice[i + 1, 14] = GST.ToString("0.00");
        //            GridInvoice[i + 1, 16] = GST1.ToString("0.00");
        //            GridInvoice[i + 1, 13] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            GridInvoice[i + 1, 15] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            GridInvoice[i + 1, 17] = Math.Round(((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
        //            CGST = Math.Round(CGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            SGST = Math.Round(SGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            IGST = Math.Round(IGST + ((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
        //            UTGST = 0.00;
        //            _TotTaxAmt = _Amount + CGST + SGST + IGST + UTGST;
        //            GridInvoice[i + 1, 23] = _TotTaxAmt.ToString("0.00");
        //            TxtSubTot.Text = _TotAmt.ToString();
        //            //GridInvoice[Currrow1 + 1, 12] = GST.ToString("0.00");
        //            //GridInvoice[Currrow1 + 1, 14] = GST.ToString("0.00");
        //            //GridInvoice[Currrow1 + 1, 16] = GST1.ToString("0.00");
        //            //GridInvoice[Currrow1 + 1, 13] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            //GridInvoice[Currrow1 + 1, 15] = Math.Round(((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            //GridInvoice[Currrow1 + 1, 17] = Math.Round(((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
        //            //CGST = Math.Round(CGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            //SGST = Math.Round(SGST + ((_Amount) * GST) / 100, 3, MidpointRounding.AwayFromZero);
        //            //IGST = Math.Round(IGST + ((_Amount) * GST1) / 100, 3, MidpointRounding.AwayFromZero);
        //            //UTGST = 0.00;

        //            //_TotTaxAmt = _Amount + CGST + SGST + IGST + UTGST;
        //            //for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
        //            //{
        //            //      // GridInvoice[Currrow1 + 1, 10] = Convert.ToDouble(_SubAmount);
        //            //    _subGridAmount = Convert.ToDouble(GridInvoice[i, 10]);
        //            //    _Totsubamount = _Totsubamount + _subGridAmount;
        //            //    GridInvoice[i, 23] = _subGridAmount.ToString("0.00");

        //            //}
        //            //  TxtSubTot.Text = _TotTaxAmt.ToString();
        //            //}
        //        }

        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        //private void GridInvoice_LeaveCell(object sender, EventArgs e)
        //{
        //    //if (chktcs.Checked == false)
        //    //{

        //        LblInsRow.Visible = false;
        //        LblDelRow.Visible = false;
        //        for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
        //        {
        //            // int currrow = GridInvoice.Row - 1;
        //            if (GridInvoice.ColSel >= 8)
        //            {
        //                Double rate = 0.00, Newrate = 0.00, diffrate = 0.00;
        //                rate = Convert.ToDouble(GridInvoice[i + 1, 7]);
        //                Newrate = Convert.ToDouble(GridInvoice[i + 1, 8]);
        //                if (Convert.ToDouble(GridInvoice[i + 1, 8]) > 0)
        //                {
        //                    diffrate = Newrate - rate;
        //                    GridInvoice[i + 1, 9] = diffrate;
        //                }
        //                CalTotal();
        //            }
        //        //}
        //    }
        //    //else
        //    //{
        //    //    CalTotal();
        //    //}
        //        // }
            
           
        //}
        private void GridInvoice_LeaveCell(object sender, EventArgs e)
        {
            if (chktcs.Checked == false)
            {

                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
                //for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                //{
                int currrow = GridInvoice.Row - 1;
                if (GridInvoice.ColSel >= 8)
                {
                    Double rate = 0.00, Newrate = 0.00, diffrate = 0.00;
                    rate = Convert.ToDouble(GridInvoice[currrow + 1, 7]);
                    Newrate = Convert.ToDouble(GridInvoice[currrow + 1, 8]);
                    if (Convert.ToDouble(GridInvoice[currrow + 1, 8]) > 0)
                    {
                        diffrate = Newrate - rate;
                        GridInvoice[currrow + 1, 9] = diffrate;
                    }
                    CalTotal();
                }

            }
            else
            {
                CalTotal();
            }
            // }


        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

           // DataTable DtData = new DataTable();
           // DataRow DRow2 = null;
           // string com = TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text;
           // DtData.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
           // DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
           // DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
           // DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
           // DtData.Columns.Add(new DataColumn("PartName", typeof(string))); ;
           // DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
           // DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
           // DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
           // DtData.Columns.Add(new DataColumn("TaxPer", typeof(double)));
           // DtData.Columns.Add(new DataColumn("CSGTPer", typeof(double)));
           // DtData.Columns.Add(new DataColumn("CGSTAmt", typeof(double)));
           // DtData.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
           // DtData.Columns.Add(new DataColumn("SGSTAmt", typeof(double)));
           // DtData.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
           // DtData.Columns.Add(new DataColumn("IGSTAmt", typeof(double)));
           // DtData.Columns.Add(new DataColumn("UGSTPer", typeof(double)));
           // DtData.Columns.Add(new DataColumn("UGSTAmt", typeof(double)));
           // DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

           // for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
           // {
           //     DRow2 = DtData.NewRow();
           //     DRow2["DebitNoteNo"] = Convert.ToString(com);
           //     DRow2["BillNo"] = Convert.ToString(GridInvoice[i + 1, 1]);
           //     DRow2["BillDate"] = Convert.ToString(GridInvoice[i + 1, 2]);
           //     DRow2["PartNo"] = Convert.ToString(GridInvoice[i + 1, 3]);
           //     DRow2["PartName"] = Convert.ToString(GridInvoice[i + 1, 5]);
           //     DRow2["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 6]);
           //     DRow2["Rate"] = Convert.ToDouble(GridInvoice[i + 1, 7]);
           //     DRow2["Amount"] = Convert.ToDouble(GridInvoice[i + 1, 8]);
           //     DRow2["TaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 9]);
           //     DRow2["CSGTPer"] = Convert.ToDouble(GridInvoice[i + 1, 10]);
           //     DRow2["CGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 11]);

           //     DRow2["SGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 12]);
           //     DRow2["SGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 13]);
           //     DRow2["IGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 14]);
           //     DRow2["IGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 15]);
           //     DRow2["UGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 16]);
           //     DRow2["UGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 17]);
           //     DRow2["SlNo"] = Convert.ToInt32(i + 1);
           //     DtData.Rows.Add(DRow2);

           // }
           //GrdDebitNote.Rows.Clear();

           //if (DtData.Rows.Count > 0)
           //     {
           //         GrdDebitNote.Rows.Clear();
           //         for (int i = 0; i < DtData.Rows.Count; i++)
           //         {
           //             GrdDebitNote.Rows.Add();
           //             GrdDebitNote.Rows[i].Cells[1].Value = DtData.Rows[i]["BillNo"].ToString();
           //             GrdDebitNote.Rows[i].Cells[2].Value = Convert.ToDateTime(DtData.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
           //             GrdDebitNote.Rows[i].Cells[3].Value = DtData.Rows[i]["Amount"].ToString();
           //             GrdDebitNote.Rows[i].Cells[4].Value = DtData.Rows[i]["Amount"].ToString();
           //             GrdDebitNote.Rows[i].Cells[6].Value = DtData.Rows[i]["Amount"].ToString();
           //            // GrdDebitNote.Rows[i].Cells[7].Value = DtData.Rows[i]["Balance"].ToString();
           //             GrdDebitNote.Rows[i].Cells[9].Value = DtData.Rows[i]["BillNo"].ToString();

           //         }
           //     }
            

                DataTable dt = new DataTable();
                GridInvoice.Rows.Count = 1;
                dt = BL.SelectNonAccDebitNote("", "BtnInvoiceProcess", "", TxtInvoiceFrom.Text, TxtInvoiceTo.Text, "", TxtSupplierCode.Text, TxtSItemCode.Text);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GridInvoice.Rows.Add();
                        GridInvoice[i + 1, 1] = dt.Rows[i]["InvoiceNo"].ToString();
                        GridInvoice[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GridInvoice[i + 1, 3] = dt.Rows[i]["PartCode"].ToString();
                        GridInvoice[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                        GridInvoice[i + 1, 5] = dt.Rows[i]["PartName"].ToString();
                        GridInvoice[i + 1, 6] = dt.Rows[i]["Qty"].ToString();
                        GridInvoice[i + 1, 7] = dt.Rows[i]["Rate"].ToString();
                        //GridInvoice[i + 1, 8] = dt.Rows[i]["PartName"].ToString();
                        GridInvoice[i + 1, 10] = dt.Rows[i]["Amount"].ToString();
                        GridInvoice[i + 1, 11] = dt.Rows[i]["GstPer"].ToString();
                        GridInvoice[i + 1, 12] = dt.Rows[i]["EDPer"].ToString();
                        GridInvoice[i + 1, 13] = dt.Rows[i]["EDAmt"].ToString();
                        GridInvoice[i + 1, 14] = dt.Rows[i]["TaxPer"].ToString();
                        GridInvoice[i + 1, 15] = dt.Rows[i]["TaxAmt"].ToString();
                        GridInvoice[i + 1, 16] = dt.Rows[i]["SerTaxPer"].ToString();
                        GridInvoice[i + 1, 17] = dt.Rows[i]["SerTaxAmt"].ToString();
                        GridInvoice[i + 1, 18] = dt.Rows[i]["SBCessPer"].ToString();
                        GridInvoice[i + 1, 19] = dt.Rows[i]["SBCessAmount"].ToString();
                        GridInvoice[i + 1, 20] = dt.Rows[i]["GrnNo"].ToString();
                        GridInvoice[i + 1, 21] = dt.Rows[i]["GrnDate"].ToString();
                        GridInvoice[i + 1, 22] = dt.Rows[i]["RectQty"].ToString();
                        //GridInvoice[i + 1, 19] = dt.Rows[i]["Remarks"].ToString();

                    }
                    if (chktcs.Checked == true)
                    {
                        CalgrandTotal();
                    }
                }

                SW.SWRowHeaderNocomp(GridInvoice);
            }
            

        private void DTPINV_ValueChanged(object sender, EventArgs e)
        {
            TxtInvoiceFrom.Text = Convert.ToDateTime(DTPINV.Text).ToString("dd/MM/yyyy");
            //if (Convert.ToDateTime(TxtInvoiceFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtInvoiceFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            //{
            //    TxtInvoiceFrom.Text = "";
            //    MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            //}
        }

        private void DTPINTO_ValueChanged(object sender, EventArgs e)
        {
            TxtInvoiceTo.Text = Convert.ToDateTime(DTPINTO.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTPINTO.Text) > SW.SWDateNow())
            {
                TxtInvoiceTo.Text = "";
            }
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                 Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
               

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            DataTable DtData = new DataTable();
            DataRow DRow2 = null;
            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtDebitNoteNo.Text;
            DtData.Columns.Add(new DataColumn("DebitNoteNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string))); ;
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("TaxPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("CSGTPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("CGSTAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("SGSTAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("IGSTAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("UGSTPer", typeof(double)));
            DtData.Columns.Add(new DataColumn("UGSTAmt", typeof(double)));
            DtData.Columns.Add(new DataColumn("DiffRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("SubTotal", typeof(double)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                DRow2 = DtData.NewRow();
                DRow2["DebitNoteNo"] = Convert.ToString(com);
                DRow2["BillNo"] = Convert.ToString(GridInvoice[i + 1, 1]);
                DRow2["BillDate"] = Convert.ToString(GridInvoice[i + 1, 2]);
                DRow2["PartNo"] = Convert.ToString(GridInvoice[i + 1, 3]);
                DRow2["PartName"] = Convert.ToString(GridInvoice[i + 1, 5]);
                DRow2["Qty"] = Convert.ToDouble(GridInvoice[i + 1, 6]);
                DRow2["Rate"] = Convert.ToDouble(GridInvoice[i + 1, 7]);

                DRow2["DiffRate"] = Convert.ToDouble(GridInvoice[i + 1, 9]);
                DRow2["Amount"] = Convert.ToDouble(GridInvoice[i + 1, 10]);
                DRow2["TaxPer"] = Convert.ToDouble(GridInvoice[i + 1, 11]);
                DRow2["CSGTPer"] = Convert.ToDouble(GridInvoice[i + 1, 12]);
                DRow2["CGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 13]);

                DRow2["SGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 14]);
                DRow2["SGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 15]);
                DRow2["IGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 16]);
                DRow2["IGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 17]);
                DRow2["UGSTPer"] = Convert.ToDouble(GridInvoice[i + 1, 18]);
                DRow2["UGSTAmt"] = Convert.ToDouble(GridInvoice[i + 1, 19]);
                DRow2["SubTotal"] = Convert.ToDouble(GridInvoice[i + 1, 23]);
                DRow2["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow2);

            }
            GrdDebitNote.Rows.Clear();

            if (DtData.Rows.Count > 0)
            {
                GrdDebitNote.Rows.Clear();
                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    GrdDebitNote.Rows.Add();
                    GrdDebitNote.Rows[i].Cells[1].Value = DtData.Rows[i]["BillNo"].ToString();
                    GrdDebitNote.Rows[i].Cells[2].Value = Convert.ToDateTime(DtData.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                    Double Amount  =Convert.ToDouble( SW.SWGet_Name("Amount", "Tbl_InvoiceDt1", "InvoiceNo",Convert.ToString( GrdDebitNote.Rows[i].Cells[1].Value)));
                    GrdDebitNote.Rows[i].Cells[3].Value = Amount.ToString("0.00");
                    GrdDebitNote.Rows[i].Cells[4].Value = DtData.Rows[i]["Amount"].ToString();
                    GrdDebitNote.Rows[i].Cells[6].Value = DtData.Rows[i]["Amount"].ToString();
                    // GrdDebitNote.Rows[i].Cells[7].Value = DtData.Rows[i]["Balance"].ToString();
                    GrdDebitNote.Rows[i].Cells[9].Value = DtData.Rows[i]["BillNo"].ToString();

                }
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            CodeGen();
            if (CmbType.Text == "Many")
            {
                label41.Visible = false;
                TxtFromInvNo.Visible = false;
                label44.Visible = false;
                TxtToInvNo.Visible = false;
                LblRate.Visible = false;
                TxtNewRate.Visible = false;
                LblPercentage.Visible = false;
                TxtDbtTax.Visible = false;
                TxttaxCode.Visible = false;
                //GridInvoice.Rows.Count = 1;
              //  GridInvoice.Rows.Count = 2;
                BtnProcess.Enabled = true;
            }
            
            else if (CmbType.Text == "Invoice In Order")
            {
                label41.Visible = true;
                TxtFromInvNo.Visible = true;
                label44.Visible = true;
                TxtToInvNo.Visible = true;
                LblRate.Visible = true;
                TxtNewRate.Visible = true;
                LblPercentage.Visible = true;
                TxtDbtTax.Visible = true;
                TxttaxCode.Visible = true;
            }
            else
            {
                GridInvoice.Rows.Count = 1;
                GridInvoice.Rows.Count = 2;
                BtnProcess.Enabled = false;
                label41.Visible = false;
                TxtFromInvNo.Visible = false;
                label44.Visible = false;
                TxtToInvNo.Visible = false;
                LblRate.Visible = false;
                TxtNewRate.Visible = false;
                LblPercentage.Visible = false;
                TxtDbtTax.Visible = false;
                TxttaxCode.Visible = false;
            }
        }

        private void TxtNewRate_TextChanged(object sender, EventArgs e)
        {
            int count = GridInvoice.Rows.Count;
            if (count > 0)
            {
                for (int i = 0; i < count - 1; i++)
                {
                    GridInvoice[i + 1, 8] = TxtNewRate.Text;
                }
            }
        }

        private void TxtDbtTax_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GSTTax1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDbtTax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("GSTTax1");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDbtTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GSTTax1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromInvNo_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text == "Invoice In Order")
            {
                if (TxtSupplierCode.Text != "")
                {
                    Callsearch("InvoiceNew");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                    TxtSupplierCode.Focus();
                }
            }
        }

        private void TxtFromInvNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text == "Invoice In Order")
                    {
                        if (TxtSupplierCode.Text != "")
                        {
                            if (e.KeyCode != Keys.Escape)
                            {
                                int keyCode = (int)Keys.F1;
                                if ((int)e.KeyCode == keyCode)
                                {
                                    Callsearch("InvoiceNew");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                    FrmV.ShowDialog(this);
                                }
                                else
                                {
                                    e.SuppressKeyPress = false;
                                    e.Handled = true;
                                }
                            }
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                            TxtSupplierCode.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromInvNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                if (GridInvoice.ColSel == 1)
                {
                    if (CmbType.Text == "Invoice In Order")
                    {
                        if (TxtSupplierCode.Text != "")
                        {
                            Callsearch("InvoiceNew");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                            TxtSupplierCode.Focus();
                        }
                    }
                }
            }
        }

        private void TxtToInvNo_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text == "Invoice In Order")
            {
                if (TxtSupplierCode.Text != "")
                {
                    Callsearch("InvoiceNew1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                    TxtSupplierCode.Focus();
                }
            }
        }

        private void TxtToInvNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text == "Invoice In Order")
                    {
                        if (TxtSupplierCode.Text != "")
                        {
                            if (e.KeyCode != Keys.Escape)
                            {
                                int keyCode = (int)Keys.F1;
                                if ((int)e.KeyCode == keyCode)
                                {
                                    Callsearch("InvoiceNew1");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                                    FrmV.ShowDialog(this);
                                }
                                else
                                {
                                    e.SuppressKeyPress = false;
                                    e.Handled = true;
                                }
                            }
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                            TxtSupplierCode.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToInvNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                if (GridInvoice.ColSel == 1)
                {
                    if (CmbType.Text == "Invoice In Order")
                    {
                        if (TxtSupplierCode.Text != "")
                        {
                            Callsearch("InvoiceNew1");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccDebitNote");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Party code", SW.strCompanyName);
                            TxtSupplierCode.Focus();
                        }
                    }
                }
            }
        }

        public void FillDtTable()
        {
            DataTable dt = new DataTable();
            GridInvoice.Rows.Count = 1;
            dt = BL.SelectNonAccDebitNote("", "BetweenInvoice", "", TxtFromInvNo.Text, TxtToInvNo.Text, "", TxtSupplierCode.Text, TxtSItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridInvoice.Rows.Add();
                    GridInvoice[i + 1, 1] = dt.Rows[i]["InvoiceNo"].ToString();
                    GridInvoice[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                    GridInvoice[i + 1, 3] = dt.Rows[i]["PartCode"].ToString();
                    GridInvoice[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    GridInvoice[i + 1, 5] = dt.Rows[i]["PartName"].ToString();
                    GridInvoice[i + 1, 6] = dt.Rows[i]["Qty"].ToString();
                    GridInvoice[i + 1, 7] = dt.Rows[i]["Rate"].ToString();
                    //GridInvoice[i + 1, 8] = dt.Rows[i]["PartName"].ToString();
                    GridInvoice[i + 1, 10] = dt.Rows[i]["Amount"].ToString();
                    GridInvoice[i + 1, 11] = dt.Rows[i]["GstPer"].ToString();
                    GridInvoice[i + 1, 12] = dt.Rows[i]["EDPer"].ToString();
                    GridInvoice[i + 1, 13] = dt.Rows[i]["EDAmt"].ToString();
                    GridInvoice[i + 1, 14] = dt.Rows[i]["TaxPer"].ToString();
                    GridInvoice[i + 1, 15] = dt.Rows[i]["TaxAmt"].ToString();
                    GridInvoice[i + 1, 16] = dt.Rows[i]["SerTaxPer"].ToString();
                    GridInvoice[i + 1, 17] = dt.Rows[i]["SerTaxAmt"].ToString();
                    GridInvoice[i + 1, 18] = dt.Rows[i]["SBCessPer"].ToString();
                    GridInvoice[i + 1, 19] = dt.Rows[i]["SBCessAmount"].ToString();
                    GridInvoice[i + 1, 20] = dt.Rows[i]["GrnNo"].ToString();
                    GridInvoice[i + 1, 21] = dt.Rows[i]["GrnDate"].ToString();
                    GridInvoice[i + 1, 22] = dt.Rows[i]["RectQty"].ToString();
                    //GridInvoice[i + 1, 19] = dt.Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GridInvoice);
        }

        private bool ChkInnerData(DataTable DataTab, String InvNo, String st)
        {
            bool ChkInnerData = false;

            String str = null;
            str = DataTab.ToString();
            if (st == "DtData")
            {
                for (int i = 0; i <= DataTab.Rows.Count - 1; i++)
                {
                    if (DataTab.Rows[i]["BillNo"].ToString() == InvNo)
                    {
                        ChkInnerData = true;
                        i += 1;
                    }
                }
            }
            return ChkInnerData;
        }


        private bool ChkInnerData1(DataTable DataTab, String InvNo, String st)
        {
            bool ChkInnerData = false;

            String str = null;
            str = DataTab.ToString();
            if (st == "DtData2")
            {
                for (int i = 0; i <= DataTab.Rows.Count - 1; i++)
                {
                    if (DataTab.Rows[i]["BillNo"].ToString() == InvNo)
                    {
                        ChkInnerData = true;
                        i += 1;
                    }
                }
            }
            return ChkInnerData;
        }

        private void label39_Click(object sender, EventArgs e)
        {

        }

        private void chktcs_CheckedChanged(object sender, EventArgs e)   
        {
            CodeGen();
            CalgrandTotal();
            if (chktcs.Checked == true)
            {
                GrdDebitNote.ReadOnly = false;
                GrdDebitNote.Columns[4].ReadOnly = false;
                GrdDebitNote.Columns[6].ReadOnly = false;
                GrdDebitNote.Columns[8].ReadOnly = false;
                GrdDebitNote.Columns[9].ReadOnly = false;
                GrdDebitNote.Columns[11].ReadOnly = true;
                GrdDebitNote.Columns[12].ReadOnly = false;
                GrdDebitNote.Columns[13].ReadOnly = false;
                GrdDebitNote.Columns[14].ReadOnly = false;


                button1.Visible = false;
                CalgrandTotal();
               // CalTCSamt();
            }
         
            else
            {
                Grandtcstotal.Visible = false;
                label47.Visible = false;
            }
          
        }

        
        private void CalgrandTotal()
        {
            try
            {
                if (chktcs.Checked == true)
                {
                    Grandtcstotal.Visible = true;
                    label47.Visible = true;



                    GrdDebitNote.Columns[4].Visible = false;
                    GrdDebitNote.Columns[6].Visible = false;
                    GrdDebitNote.Columns[7].Visible = false;
                    //GrdDebitNote.Columns[8].Visible = false;
                    GrdDebitNote.Columns[9].Visible = false;
                    GrdDebitNote.Columns[12].Visible = false;
                    GrdDebitNote.Columns[13].Visible = false;
                    GrdDebitNote.Columns[14].Visible = false;
                    GrdDebitNote.Columns[19].Visible = true;
                    GrdDebitNote.Columns[6].ReadOnly = false;
                    GrdDebitNote.Columns[1].HeaderText = "Description";
                    GrdDebitNote.Columns[20].HeaderText = "Remarks";

                    int selectedrow;
                    double _TottcsTaxAmt = 0, _MaAmount = 0.00, _TotAmt = 0.00, _subGridAmount = 0.00, _grandamount = 0.00;
                    Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00, _Totsubamount = 0.00;
                    for (int j = 0; j < GridInvoice.Rows.Count - 1; j++)
                    {
                        CGST = Convert.ToDouble(GridInvoice[j + 1, 13]);
                        SGST = Convert.ToDouble(GridInvoice[j + 1, 15]);
                        IGST = Convert.ToDouble(GridInvoice[j + 1, 17]);

                        UTGST = 0.00;
                        _MaAmount = Convert.ToDouble(GridInvoice[j + 1, 10]);

                        _TottcsTaxAmt = _MaAmount + CGST + SGST + IGST + UTGST;
                        _grandamount = _grandamount + _TottcsTaxAmt;




                    }
                    Grandtcstotal.Text = _grandamount.ToString("0.00");

                    for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
                    {
                        // GridInvoice[Currrow1 + 1, 10] = Convert.ToDouble(_SubAmount);
                        _subGridAmount = Convert.ToDouble(GridInvoice[i + 1, 10]);
                        _Totsubamount = _Totsubamount + _subGridAmount;
                        GridInvoice[i + 1, 23] = _subGridAmount.ToString("0.00");

                    }
                    TxtSubTot.Text = _Totsubamount.ToString();

                    //int Currentrow = GridInvoice.Row + 1;
                    //_TAmt = Convert.ToDouble(GridInvoice[Currentrow + 1, 3]);
                    //_Tper = Convert.ToDouble(GridInvoice[Currentrow + 1, 11]);
                    // _TCSamt = Convert.ToDouble(_TAmt * _Tper / 100);
                    // GridInvoice[Currentrow + 1, 20] = _TCSamt.ToString("0.00");


                }

               

                else
                {
                    GrdDebitNote.Columns[4].Visible = true;
                    GrdDebitNote.Columns[6].Visible = true;
                    GrdDebitNote.Columns[7].Visible = true;
                    //GrdDebitNote.Columns[8].Visible = false;
                    GrdDebitNote.Columns[9].Visible = true;
                    GrdDebitNote.Columns[12].Visible = true;
                    GrdDebitNote.Columns[13].Visible = true;
                    GrdDebitNote.Columns[14].Visible = true;
                    GrdDebitNote.Columns[19].Visible = false;
                    GrdDebitNote.Columns[6].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void CalSupTotal()
        {
            try
            {
                if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary"))
                {
                    GrdDebitNote.Columns[6].ReadOnly = true;
                    double _Suprate = 0.00, _Supamt = 0.00, _Supdbamt = 0.00, _Totsupamt = 0.00; 
                    Double _Amount, _GridAmount, _TotalAmt, GST, GST1, CGST, SGST, IGST, UTGST;
                _Amount = 0; _TotalAmt = 0; GST = 0; GST1 = 0; CGST = 0; SGST = 0; IGST = 0; UTGST = 0;
                 
                    GrdDebitNote.Columns[7].Visible = false;
                    GrdDebitNote.Columns[3].HeaderText = "Quantity";
                    GrdDebitNote.Columns[4].HeaderText = "Rate";
                   // GrdDebitNote.Columns[4].ReadOnly = true;

                    for (int i = 0; i < GrdDebitNote.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value) != 0 && Convert.ToDouble(GrdDebitNote.Rows[i].Cells[4].Value) != 0)
                        {

                            _Suprate = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value);
                            _Supamt = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[4].Value);
                            _Supdbamt = (_Suprate * _Supamt);
                            _Totsupamt = _Totsupamt + _Supdbamt;
                            GrdDebitNote.Rows[i].Cells[6].Value = _Supdbamt;
                            //GrdDebitNote[i + 1, 6] = Convert.ToString(_Totsupamt);                 
                            GrdDebitNote.Columns[6].ReadOnly = true;
                        }

                    }

                    for (int i = 0; i < GrdDebitNote.RowCount - 1; i++)
                    {
                        _Amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);
                        //GrdDebitNote.Rows[i].Cells[6].Value = Convert.ToDouble(_Amount);
                        ////_GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        //_GridAmount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value); //+ Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                       _GridAmount= Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);
                        _GridAmount = _GridAmount + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[12].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdDebitNote.Rows[i].Cells[14].Value);
                        _TotalAmt = _TotalAmt + _GridAmount;
                        //GrdDebitNote.Rows[i].Cells[8].Value = "Debit";
                        /*------------GST Calculation------------------*/
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) > 0.00)
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            }
                            if (TxtSupplierCode.Text != "")
                            {
                                VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtSupplierCode.Text);
                            }
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);
                            }
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = 0.00;
                        }
                        GrdDebitNote.Rows[i].Cells["CGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["SGST"].Value = (_Amount * GST) / 100;
                        GrdDebitNote.Rows[i].Cells["IGST"].Value = (_Amount * GST1) / 100;

                        CGST = CGST + (_Amount * GST) / 100;
                        SGST = SGST + (_Amount * GST) / 100;
                        IGST = IGST + (_Amount * GST1) / 100;
                        UTGST = 0.00;

                        string strAccCode = "";
                        string strAccName = "";
                        string MainCode = "";
                        String GSTName = "";
                        double amount = 0;
                        DataRow DRow8;

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[0].Cells[0].Value)))
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(GrdDebitNote.Rows[i].Cells[0].Value)))
                            {

                                MainCode = Convert.ToString(GrdDebitNote.Rows[i].Cells["TaxCode"].Value);
                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value);

                                int js = 0;
                                if (LState == VState)
                                {
                                    js = 2;
                                }
                                else
                                {
                                    js = 1;
                                }
                                for (int j = 0; j < js; j++)
                                {

                                    if (js == 2)
                                    {

                                        if (!string.IsNullOrEmpty(MainCode))
                                        {
                                            if (j == 0)
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode1", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "CGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["CGST"].Value);
                                            }
                                            else
                                            {
                                                strAccCode = SW.SWGet_Name("AccCode2", "Tbl_TaxMaster", "TaxCode", MainCode); ;
                                                strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                                GSTName = "SGST";
                                                amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["SGST"].Value);
                                            }
                                        }
                                        else
                                        {
                                            strAccCode = ""; strAccName = ""; amount = 0.00;
                                        }
                                    }
                                    else
                                    {
                                        strAccCode = SW.SWGet_Name("AccCode3", "Tbl_TaxMaster", "TaxCode", MainCode);
                                        strAccName = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", strAccCode);
                                        GSTName = "IGST";
                                        amount = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["IGST"].Value);
                                    }

                                    DRow8 = DtAccountDet.NewRow();
                                    DRow8["ProductCode"] = Convert.ToString(strAccCode);
                                    DRow8["MainGroup"] = Convert.ToString(GSTName);
                                    DRow8["AccCode"] = Convert.ToString(strAccCode);
                                    DRow8["AccName"] = Convert.ToString(strAccName);
                                    DRow8["Value"] = Convert.ToDouble(amount);
                                    DtAccountDet.Rows.Add(DRow8);
                                }
                            }
                        }
                    }
                    TxtTotalAmount.Text = (_TotalAmt.ToString());
                }
            }
            

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
      


        //private void CalgrandTotal()
        //{
        //    try
        //    {
        //        if (chktcs.Checked == true)
        //        {
        //            Grandtcstotal.Visible = true;
        //            label47.Visible = true;



        //            GrdDebitNote.Columns[4].Visible = false;
        //            GrdDebitNote.Columns[6].Visible = false;
        //            GrdDebitNote.Columns[7].Visible = false;
        //            //GrdDebitNote.Columns[8].Visible = false;
        //            GrdDebitNote.Columns[9].Visible = false;
        //            GrdDebitNote.Columns[12].Visible = false;
        //            GrdDebitNote.Columns[13].Visible = false;
        //            GrdDebitNote.Columns[14].Visible = false;
        //            GrdDebitNote.Columns[19].Visible = true;
        //            GrdDebitNote.Columns[1].HeaderText = "Description";
        //            GrdDebitNote.Columns[20].HeaderText = "Remarks";

        //            int selectedrow;
        //            double _TottcsTaxAmt = 0, _MaAmount = 0.00, _TotAmt = 0.00, _subGridAmount = 0.00, _grandamount = 0.00;
        //            Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00, _Totsubamount = 0.00;
        //            for (int j = 0; j < GridInvoice.Rows.Count - 1; j++)
        //            {
        //                 CGST=Convert.ToDouble(GridInvoice[j + 1, 13]);
        //                 SGST=Convert.ToDouble(GridInvoice[j + 1, 15]);
        //                 IGST=Convert.ToDouble(GridInvoice[j + 1, 17]);
                   
        //                UTGST = 0.00;
        //                _MaAmount = Convert.ToDouble(GridInvoice[j + 1, 10]);

        //                _TottcsTaxAmt = _MaAmount + CGST + SGST + IGST + UTGST;
        //                _grandamount = _grandamount + _TottcsTaxAmt;




        //            }
        //            Grandtcstotal.Text = _grandamount.ToString("0.00");

        //            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
        //            {
        //                // GridInvoice[Currrow1 + 1, 10] = Convert.ToDouble(_SubAmount);
        //                _subGridAmount = Convert.ToDouble(GridInvoice[i + 1, 10]);
        //                _Totsubamount = _Totsubamount + _subGridAmount;
        //                GridInvoice[i + 1, 23] = _subGridAmount.ToString("0.00");

        //            }
        //            TxtSubTot.Text = _Totsubamount.ToString();
                   
        //            //int Currentrow = GridInvoice.Row + 1;
        //            //_TAmt = Convert.ToDouble(GridInvoice[Currentrow + 1, 3]);
        //            //_Tper = Convert.ToDouble(GridInvoice[Currentrow + 1, 11]);
        //            // _TCSamt = Convert.ToDouble(_TAmt * _Tper / 100);
        //            // GridInvoice[Currentrow + 1, 20] = _TCSamt.ToString("0.00");
                          

        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }

       // }

        private void CalTCSamt()    
        {
            try
            {

                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                double _TAmt = 0.00, _Tper = 0.00;
                String _TCSamt = "", _Fintcsamt = ""; ;

                if (chktcs.Checked == true)
                {
                    // int Currentrow = GrdDebitNote.Row + 1;
                    for (int i = 0; i < GrdDebitNote.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) != 0)
                        {


                            _TAmt = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[3].Value.ToString());
                            _Tper = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);

                            _TCSamt = Convert.ToString(_TAmt * _Tper / 100);
                            Double tcsamountfinal = Convert.ToDouble(_TCSamt);
                            //_Fintcsamt =STCOM.STRndFormatNo(Convert.ToDouble(_TCSamt), 2).ToString();
                            _Fintcsamt = tcsamountfinal.ToString("0.00");
                            //GrdDebitNote.Rows[i].Cells[19].Value = Convert.ToString(_TCSamt);
                            //string strSearch =string.Empty;

                            string[] TCSAMOUNT;
                            TCSAMOUNT = _Fintcsamt.Split(".".ToCharArray());
                            //strSearch = TCSAMOUNT;
                            String beforedecimal = TCSAMOUNT[0];
                            Double value = Convert.ToDouble(beforedecimal);
                            String afterdecimal = "";

                            //if (Convert.ToString(TCSAMOUNT[1]) != "" || Convert.ToString(TCSAMOUNT[1]) != null)
                            // {
                            afterdecimal = TCSAMOUNT[1];
                            Double value1 = Convert.ToDouble(afterdecimal);
                            //}
                            if (Convert.ToString(afterdecimal) != "00")
                            {
                                // GrdDebitNote.Rows[i].Cells[19].Value = _TCSamt + 1;

                                GrdDebitNote.Rows[i].Cells[19].Value = Convert.ToDouble(value + 1);


                            }
                            else
                            {
                                // GrdDebitNote.Rows[i].Cells[19].Value = _TCSamt;
                                GrdDebitNote.Rows[i].Cells[19].Value = STCOM.STRndFormatNo(Convert.ToDouble(_TCSamt), 0).ToString();
                            }
                            // if ((double)RoundTotal <= .50)
                            //  Total = (int)Total;
                            // else
                            //  Total = (int)Total + 1;
                            // lblTotal.Text = Total.ToString();
                        }

                    }
                    double _Totbillamt = 0.00, _Tottcsamt = 0.00;
                    for (int j = 0; j < GrdDebitNote.Rows.Count - 1; j++)
                    {

                        //_Totbillamt = Convert.ToDouble(GrdDebitNote.Rows[j].Cells[3].Value);
                        _Tottcsamt = Convert.ToDouble(GrdDebitNote.Rows[j].Cells[19].Value);
                    }
                    TxtTotalAmount.Text = Convert.ToString(_Tottcsamt);
                }

                else if ((chktcs.Checked == false) && (CmbType.Text == "Supplementary"))
                {
                    for (int i = 0; i < GrdDebitNote.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value) != 0)
                        {


                            _TAmt = Convert.ToDouble(GrdDebitNote.Rows[i].Cells[6].Value.ToString());
                            _Tper = Convert.ToDouble(GrdDebitNote.Rows[i].Cells["GSTPercentage"].Value);

                        }

                    }
                    double _Totbillamt = 0.00, _Tottcsamt = 0.00;
                    for (int j = 0; j < GrdDebitNote.Rows.Count - 1; j++)
                    {

                        //_Totbillamt = Convert.ToDouble(GrdDebitNote.Rows[j].Cells[3].Value);
                        _Tottcsamt = Convert.ToDouble(GrdDebitNote.Rows[j].Cells[19].Value);
                    }
                    TxtTotalAmount.Text = Convert.ToString(_Tottcsamt);
                }
            }


            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        private void Grandtcstotal_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdDebitNote_MouseLeave(object sender, EventArgs e)
        {
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridInvoice[i + 1, 12]) == "")
                {
                    GridInvoice[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(GridInvoice[i + 1, 6]) == "")
                {
                    GridInvoice[i + 1, 6] = "0.00";
                }
               
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbRef.Text == "New Ref")
            {
                BtnProcess.Visible = false;
                GrpINvoice.Visible = false;
                GrdDebitNote.ReadOnly = false;
            }
            else
            {
                BtnProcess.Visible = true;
                GrpINvoice.Visible = true;
                GrdDebitNote.ReadOnly = false;
            }
        }

        private void dataGridViewEx1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSDebitNote.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                        //FrmNonAccontsDebitNote_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = true;
                        TxtSupplierCode.Enabled = false;

                        string Credit = (Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value));
                        //TxtDebitNoteNo.Text = Credit.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtDebitNoteNo.Text = Credit.ToString().Substring(6);
                        TxtDebitNoteDate.Text = Convert.ToDateTime(GrdSDebitNote.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable(Credit, "SelectHd");
                        DisplayDtTable(Credit, "SelectDt");
                        DisplayAccountDtTable(Credit, "SelectAccountDt");
                        DisplayPendingDetails(Credit, "PendingDetails");
                        DisplayCostCenter(Credit, "SelectCostDt");
                        DisplayInvoice(Credit, "SelectInvoice");


                        AccountTotalCal();
                        TbCtrlDebitNote.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        //if (chktcs.Checked == true)
                        //{
                        //    CalgrandTotal();
                        //    CalTCSamt();
                        //}
                        if (chktcs.Checked == true)
                        {

                            CalTCSamt();
                        }
                        CalgrandTotal();
                    }
                    else if (GrdSDebitNote.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Non Accounts Debit Note");
                        //FrmNonAccontsDebitNote_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectNonAccDebitNote(Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value), "Delete", MdlAuto.StrUserName, "", "", "", "", "");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value), "GDN", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid("");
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

        private void GrdSDebitNote_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {

                SW.SWRowHeaderNo(GrdSDebitNote);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdDebitNote_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }
    }
}
