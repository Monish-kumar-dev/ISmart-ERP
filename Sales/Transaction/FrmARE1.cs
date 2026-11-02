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
using Microsoft.VisualBasic;

namespace SWOT_MFG
{
    public partial class FrmARE1 : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        string CT1No, CT1Date;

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

        public FrmARE1()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void DisplayDtTable(string SINo)
        {
            try
            {                
                DataSet DS = new DataSet();
                DS = BL.ARE1select(SINo, "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdAre1.Rows.Add();
                        GrdAre1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["InvoiceNo"].ToString();
                        string dt;
                        dt = Convert.ToString(DS.Tables[0].Rows[i]["InviceDate"].ToString());
                        if (dt.ToString() == "")
                        {
                            GrdAre1.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GrdAre1.Rows[i].Cells[1].Value = Convert.ToDateTime(dt).ToString("dd/MM/yyyy");
                        }
                        GrdAre1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GrdAre1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["DescriptionOfPackage"].ToString();
                        GrdAre1.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["GrossWeight"].ToString();
                        GrdAre1.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["NoOfPackage"].ToString();
                        GrdAre1.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["DescriptionOdGoods"].ToString();
                        GrdAre1.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Quantity"].ToString();
                        GrdAre1.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdAre1.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdAre1.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["DisPer"].ToString();
                        GrdAre1.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["DisAmt"].ToString();
                        GrdAre1.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["TotAmount"].ToString();
                        GrdAre1.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["ExportQty"].ToString();
                        GrdAre1.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["CustPartNo"].ToString();
                        GrdAre1.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["CustPartName"].ToString();
                        GrdAre1.Rows[i].Cells[16].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String SINo)
        {
            try
            {                
                DataSet DS = new DataSet();
                DS = BL.ARE1select(SINo, "SelectHd");               
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SIDate"]) == "")
                    {
                        TxtDate.Text = "";
                    }
                    else
                    {
                        TxtDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SIDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                    TxtRange.Text = DS.Tables[0].Rows[0]["Range"].ToString();
                    TxtDevision.Text = DS.Tables[0].Rows[0]["Devision"].ToString();
                    TxtCT1OrdNo.Text = DS.Tables[0].Rows[0]["CT1OrderNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["CT1OrderDate"]) == "")
                    {
                        TxtCT1OrdDate.Text = "";
                    }
                    else
                    {
                        TxtCT1OrdDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["CT1OrderDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtBearingNo.Text = DS.Tables[0].Rows[0]["BearingNo"].ToString();
                    TxtBearingRs.Text = DS.Tables[0].Rows[0]["BearingRs"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["BearingDate"]) == "")
                    {
                        TxtBearingDate.Text = "";
                    }
                    else
                    {
                        TxtBearingDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["BearingDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtEdPer.Text = DS.Tables[0].Rows[0]["EdPer"].ToString();
                    TxtEdAmt.Text = DS.Tables[0].Rows[0]["EdAmt"].ToString();
                    TxtCess.Text = DS.Tables[0].Rows[0]["CessPer"].ToString();
                    TxtCessAmt.Text = DS.Tables[0].Rows[0]["CessAmt"].ToString();
                    TxtSHCessPer.Text = DS.Tables[0].Rows[0]["ShCessPer"].ToString();
                    TxtSHCessAmt.Text = DS.Tables[0].Rows[0]["ShCessAmt"].ToString();
                    TxtDateTimeRemoval.Text = DS.Tables[0].Rows[0]["TimeofRemoval"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtSubTotal.Text = DS.Tables[0].Rows[0]["SubTotal"].ToString();
                    TxtNetAmt.Text = DS.Tables[0].Rows[0]["NetTotal"].ToString();
                    TxtRndAmt.Text = DS.Tables[0].Rows[0]["RndAmt"].ToString();
                    TxtPackDes.Text = DS.Tables[0].Rows[0]["PackageDes"].ToString();
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            int _intIncNo = SW.SWGetMaxCode("Tbl_ARE1Hd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtSINo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        private void digit()
        {
            if (TxtEdPer.Text == "") TxtEdPer.Text = "0.00";
            if (TxtEdAmt.Text == "") TxtEdAmt.Text = "0.00";
            if (TxtCess.Text == "") TxtCess.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtSHCessPer.Text == "") TxtSHCessPer.Text = "0.00";
            if (TxtSHCessAmt.Text == "") TxtSHCessAmt.Text = "0.00";
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtNetAmt.Text == "") TxtNetAmt.Text = "0.00";
            if (TxtRndAmt.Text == "") TxtRndAmt.Text = "0.00";
        }

        private void TxtboxClear()
        {
            TxtCess.Clear();
            TxtCessAmt.Clear();
            TxtSHCessPer.Clear();
            TxtSHCessAmt.Clear();
            TxtEdPer.Clear();
            TxtEdAmt.Clear();
            TxtSubTotal.Clear();
            TxtRndAmt.Clear();
            TxtNetAmt.Clear();
            digit();
        }

        private void CalculateNetTotal()
        {
            digit();
            if (Convert.ToDouble(TxtSubTotal.Text) > 0)
            {

                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();

                if (TxtEdPer.Text != "")
                {
                    Double Edper = Convert.ToDouble(TxtEdPer.Text);
                    Double Ed = Edper * (Convert.ToDouble(TxtSubTotal.Text) / 100);
                    TxtEdAmt.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                }
                if (TxtCess.Text != "")
                {
                    float Cessper = float.Parse(TxtCess.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(TxtEdAmt.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtSHCessPer.Text != "")
                {
                    float SHper = float.Parse(TxtSHCessPer.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(TxtEdAmt.Text)) / 100);
                    TxtSHCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtEdAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text));
                TxtNetAmt.Text = NetAmt.ToString();
                TxtRndAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                TxtCessAmt.Text = "0.00";
                TxtSHCessAmt.Text = "0.00";
                TxtEdAmt.Text = "0.00";
                TxtSubTotal.Text = "0.00";
                TxtNetAmt.Text = "0.00";
                TxtRndAmt.Text = "0.00";
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String Type = "";
            if (StrAction == "Save")
            {
                Type = "Insert";
                InsertTable(Type);
            }
            else if (StrAction == "Update")
            {
                Type = "Update";
                InsertTable(Type);
            }
            else if (StrAction == "Delete")
            {
                Type = "Delete";
                InsertTable(Type);
            }
        }

        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtSINo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SINo", typeof(String)));
            DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("InviceDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("DescriptionOfPackage", typeof(String)));
            DtData.Columns.Add(new DataColumn("GrossWeight", typeof(String)));
            DtData.Columns.Add(new DataColumn("NoOfPackage", typeof(String)));
            DtData.Columns.Add(new DataColumn("DescriptionOdGoods", typeof(String)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("DisPer", typeof(String)));
            DtData.Columns.Add(new DataColumn("DisAmt", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("ExportQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustPartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RowNo", typeof(int)));

            for (int i = 0; i < GrdAre1.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SINo"] = Convert.ToString(com);
                DRow["InvoiceNo"] = Convert.ToString(GrdAre1.Rows[i].Cells[0].Value);
                DRow["InviceDate"] = Convert.ToString(GrdAre1.Rows[i].Cells[1].Value);
                DRow["PartCode"] = Convert.ToString(GrdAre1.Rows[i].Cells[2].Value);
                DRow["DescriptionOfPackage"] = Convert.ToString(GrdAre1.Rows[i].Cells[3].Value);
                DRow["GrossWeight"] = Convert.ToString(GrdAre1.Rows[i].Cells[4].Value);
                DRow["NoOfPackage"] = Convert.ToString(GrdAre1.Rows[i].Cells[5].Value);
                DRow["DescriptionOdGoods"] = Convert.ToString(GrdAre1.Rows[i].Cells[6].Value);
                DRow["Quantity"] = Convert.ToString(GrdAre1.Rows[i].Cells[7].Value);
                DRow["Rate"] = Convert.ToString(GrdAre1.Rows[i].Cells[8].Value);
                DRow["Amount"] = Convert.ToString(GrdAre1.Rows[i].Cells[9].Value);
                DRow["DisPer"] = Convert.ToString(GrdAre1.Rows[i].Cells[10].Value);
                DRow["DisAmt"] = Convert.ToString(GrdAre1.Rows[i].Cells[11].Value);
                DRow["TotAmount"] = Convert.ToString(GrdAre1.Rows[i].Cells[12].Value);
                DRow["ExportQty"] = Convert.ToString(GrdAre1.Rows[i].Cells[13].Value);
                DRow["CustPartNo"] = Convert.ToString(GrdAre1.Rows[i].Cells[14].Value);
                DRow["CustPartName"] = Convert.ToString(GrdAre1.Rows[i].Cells[15].Value);
                DRow["Remarks"] = Convert.ToString(GrdAre1.Rows[i].Cells[16].Value);

                DRow["RowNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String EdAmtWord, CessAmtWord, ShCessAmtWord, RndAmtWord;
            EdAmtWord = SW.SWAmtToWord(TxtEdAmt.Text);
            CessAmtWord = SW.SWAmtToWord(TxtCessAmt.Text);
            ShCessAmtWord = SW.SWAmtToWord(TxtSHCessAmt.Text);
            RndAmtWord = SW.SWAmtToWord(TxtRndAmt.Text);

            DtInsert = BL.ARE1(com.ToString(), TxtDate.Text, TxtSINo.Text, TxtAccYear.Text, TxtCustCode.Text, TxtCustName.Text, TxtRange.Text, TxtDevision.Text, TxtCT1OrdNo.Text,
            TxtCT1OrdDate.Text, TxtBearingNo.Text, TxtBearingRs.Text, TxtBearingDate.Text, TxtEdPer.Text, TxtEdAmt.Text, TxtCess.Text, TxtCessAmt.Text, TxtSHCessPer.Text, 
            TxtSHCessAmt.Text, TxtDateTimeRemoval.Text, TxtRemarks.Text, TxtSubTotal.Text, TxtNetAmt.Text, TxtRndAmt.Text, EdAmtWord, CessAmtWord, ShCessAmtWord,
            RndAmtWord, Type, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, TxtPackDes.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdAre1.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtboxClear();
                FillGrid();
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
                    case "ARE1":
                        SW.SWComSearch("select SINo,SIDate,CustomerCode,CustomerName,CT1OrderNo,CT1OrderDate from Tbl_ARE1Hd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "ARE1", "SINo", "SIDate", this, "where", "SINo", "Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "CT1OrderNo", "CT1 Order No", "CT1OrderDate", "CT1 Order Date", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from ViwExportInvARE1Pnd", "Customer", "CustomerCode", "CustomerName", this, " ", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Invoice":

                        SW.SWComSearch("select ExportInvoiceNo,ExportInvoiceDt,PartNo,PartName,PndQty from ViwExportInvARE1Pnd where CustomerCode='" + TxtCustCode.Text + "'", "Invoice", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", "Invoice No", "Invoice Date", "Asc", "PartNo", "Part Code", "PartName", "Part Name", "PndQty", "Quantity", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "ARE1":
                        String sp = FrmView.listvar;
                        String[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSINo.Text = sps[0];
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(FrmView.listvar);
                        DisplayDtTable(FrmView.listvar);
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        GrdAre1.Focus();
                        break;

                    case "Invoice":
                        int RowCount = GrdAre1.RowCount;
                        if ((GrdAre1.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdAre1, FrmView.listvar, FrmView.ListSubVar1, 0, 6))
                            {
                                RowCount = GrdAre1.RowCount;
                                GrdAre1.Rows.Add();
                                GrdAre1.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdAre1.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdAre1.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdAre1.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GrdAre1.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar3;
                                GrdAre1.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar3;
                                GrdAre1.Rows[RowCount - 1].Cells[8].Value = SW.SWGetTblFld("Rate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                GrdAre1.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdAre1.CurrentCell = GrdAre1.Rows[RowCount - 1].Cells[2];
                                //CT1No = SW.SWGetTblFld("CTNo", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                //if (Convert.ToString(SW.SWGetTblFld("CTDate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "")) == "")
                                //{
                                //    CT1Date = "";
                                //}
                                //else
                                //{
                                //    CT1Date = Convert.ToDateTime(SW.SWGetTblFld("CTDate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "")).ToString("dd/MM/yyyy");
                                //}
                                GrdAre1.Rows[RowCount - 1].Cells[10].Value = "0";
                                GrdAre1.Rows[RowCount - 1].Cells[11].Value = "0";
                                GrdAre1.CurrentRow.Cells[14].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GrdAre1.CurrentRow.Cells[15].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                //AddCT();
                                TAX();
                            }

                            else
                            {
                                MessageBox.Show("This Invoice No is Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdAre1, FrmView.listvar, FrmView.ListSubVar1, 0, 6))
                            {
                                GrdAre1.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdAre1.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdAre1.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdAre1.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                GrdAre1.CurrentRow.Cells[7].Value = FrmView.ListSubVar3;
                                GrdAre1.CurrentRow.Cells[13].Value = FrmView.ListSubVar3;
                                GrdAre1.CurrentRow.Cells[8].Value = SW.SWGetTblFld("Rate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                GrdAre1.CurrentRow.Cells[2].Selected = true;
                                GrdAre1.CurrentCell = GrdAre1.CurrentRow.Cells[2];
                                CT1No = SW.SWGetTblFld("CTNo", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                if (Convert.ToString(SW.SWGetTblFld("CTDate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "")) == "")
                                {
                                    CT1Date = "";
                                }
                                else
                                {
                                    CT1Date = Convert.ToDateTime(SW.SWGetTblFld("CTDate", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "")).ToString("dd/MM/yyyy");
                                }
                                //GrdAre1.CurrentRow.Cells[10].Value = SW.SWGetTblFld("DisPer", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                //GrdAre1.CurrentRow.Cells[11].Value = SW.SWGetTblFld("DisAmt", "Tbl_InvoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1, "", "");
                                GrdAre1.CurrentRow.Cells[14].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GrdAre1.CurrentRow.Cells[15].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                AddCT();
                                TAX();
                            }
                            else
                            {
                                MessageBox.Show("This Invoice No is Already Exist", SW.strCompanyName);
                            }
                        }
                        SubTotal();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddCT()
        {
            if (TxtCT1OrdNo.Text == "")
            {
                TxtCT1OrdNo.Text = SW.DuplicateFilter(CT1No);
            }
            else
            {
                String CT1OrdNo;
                CT1OrdNo = TxtCT1OrdNo.Text + ',' + CT1No.ToString();
                TxtCT1OrdNo.Text = SW.DuplicateFilter(CT1OrdNo);
            }
            if (TxtCT1OrdDate.Text == "")
            {
                TxtCT1OrdDate.Text = SW.DuplicateFilter(CT1Date.ToString());
            }
            else
            {
                String CT1OrdDate;
                CT1OrdDate = TxtCT1OrdDate.Text + ',' + CT1Date.ToString();
                TxtCT1OrdDate.Text = SW.DuplicateFilter(CT1OrdDate);
            }
        }

        private void TAX()
        {
            TxtEdPer.Text = "12.00";
            TxtCess.Text = "2.00";
            TxtSHCessPer.Text = "1.00";
        }

        private void FillGrid()
        {
            GrdType.Rows.Clear();           
            DataSet DS = new DataSet();
            DS = BL.ARE1select("", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SINo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SIDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                }
            }
        }

        private void SubTotal()
        {
            Double _Rate, _Amount, _TotAmt, _DiscountAmt, _DiscountPer, _GridAmount;
            _TotAmt = 0; _DiscountPer = 0;
            Double _Qty = 0, TotalAmt;
            for (int i = 0; i < GrdAre1.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdAre1.Rows[i].Cells[7].Value);
                _Rate = Convert.ToDouble(GrdAre1.Rows[i].Cells[8].Value);
                _DiscountPer = Convert.ToDouble(GrdAre1.Rows[i].Cells[9].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdAre1.Rows[i].Cells[11].Value = Convert.ToDouble(_Amount);
                _DiscountAmt = (_Amount * _DiscountPer / 100);
                GrdAre1.Rows[i].Cells[10].Value = _DiscountAmt.ToString();
                _GridAmount = Convert.ToDouble(GrdAre1.Rows[i].Cells[11].Value);
                GrdAre1.Rows[i].Cells[12].Value = Convert.ToDouble(GrdAre1.Rows[i].Cells[11].Value) - Convert.ToDouble(GrdAre1.Rows[i].Cells[10].Value);
                TotalAmt = Convert.ToDouble(GrdAre1.Rows[i].Cells[12].Value);
                _TotAmt = _TotAmt + TotalAmt;
            }
            TxtSubTotal.Text = _TotAmt.ToString();
            CalculateNetTotal();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                    
                    GrdAre1.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    CodeGen();
                    StrAction = "Save";
                    TxtboxClear();
                    FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSWoNo.Clear();
                FillGrid();              
                TxtSWoNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        FrmARE1_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSINo.Text = sps[0];
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        TblCtrlCustomerWO.SelectedTab = Add;                     
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        FrmARE1_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.ARE1delete(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSWoNo.Clear();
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSWoNo.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.ARE1select(FrmView.listvar, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SINo"].ToString();
                            GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SIDate"]).ToString("dd/MM/yyyy");                            
                            GrdType.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ARE1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ARE1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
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

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ARE1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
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

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlCustomerWO_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {               
                if (TblCtrlCustomerWO.SelectedTab.Text == "Edit")
                {
                    GrdAre1.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdAre1.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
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
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdAre1))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmARE1_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdAre1);
                SW.SWRowHeaderNo(GrdAre1);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmARE1_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmARE1_FormClosing(object sender, FormClosingEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmARE1_Activated(object sender, EventArgs e)
        {
            try
            {

                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAre1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                    FrmV.Show(this);
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAre1.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                SubTotal();
                if (GrdAre1.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }

                if (Convert.ToString(GrdAre1.CurrentRow.Cells[0].Value) == "")
                {
                    GrdAre1.CurrentRow.Cells[2].ReadOnly = true;
                    GrdAre1.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAre1.CurrentRow.Cells[4].ReadOnly = true;
                    GrdAre1.CurrentRow.Cells[5].ReadOnly = true;
                    GrdAre1.CurrentRow.Cells[8].ReadOnly = true;
                    GrdAre1.CurrentRow.Cells[10].ReadOnly = true;
                }
                else
                {
                    GrdAre1.CurrentRow.Cells[2].ReadOnly = false;
                    GrdAre1.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAre1.CurrentRow.Cells[4].ReadOnly = false;
                    GrdAre1.CurrentRow.Cells[5].ReadOnly = false;
                    GrdAre1.CurrentRow.Cells[8].ReadOnly = false;
                    GrdAre1.CurrentRow.Cells[10].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                lblhelp1.Visible = false;
                if (GrdAre1.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }

                else
                {
                    LblDelRow.Visible = false;
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            int RowCount = GrdAre1.RowCount;
            for (int i = 0; i < GrdAre1.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdAre1.Rows[i].Cells[9].Value) != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(GrdAre1.Rows[i].Cells[9].Value)))
                    {
                        GrdAre1.Rows[i].Cells[10].Value = "";
                        GrdAre1.Rows[RowCount - 1].Cells[9].Selected = true;
                        GrdAre1.CurrentCell = GrdAre1.Rows[RowCount - 1].Cells[9];
                    }
                }
            }
        }

        private void GrdAre1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAre1, 0, 13);
                }
                if ((int)e.KeyCode == (int)Keys.F1)
                {
                    if (GrdAre1.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String InvoiceNo, Description;
                    if (GrdAre1.RowCount > 1)
                    {
                        SW.STRowDelete(GrdAre1);
                    }
                    for (int i = 0; i < GrdAre1.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdAre1.Rows[i].Cells[4].Value) != "")
                        {
                            InvoiceNo = Convert.ToString(GrdAre1.Rows[i].Cells[0].Value);
                            Description = Convert.ToString(GrdAre1.Rows[i].Cells[6].Value);
                            AddCT();
                        }
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAre1.Rows.Insert(GrdAre1.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAre1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdAre1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                    FrmV.Show(this);
                }
                else if (GrdAre1.CurrentCell.ColumnIndex == 10)
                {
                    int RowCount = GrdAre1.RowCount;
                    for (int i = 0; i < GrdAre1.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdAre1.Rows[i].Cells[10].Value) != "")
                        {
                            if (SW.SWPercentChk(Convert.ToDouble(GrdAre1.Rows[i].Cells[10].Value)))
                            {
                                GrdAre1.Rows[i].Cells[10].Value = "";
                                GrdAre1.Rows[RowCount - 1].Cells[10].Selected = true;
                                GrdAre1.CurrentCell = GrdAre1.Rows[RowCount - 1].Cells[10];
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

        private void GrdAre1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAre1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAre1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAre1);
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
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtDate.Text != "")
            {
                SW.IsDate(TxtDate.Text);
                string date = TxtDate.Text;
                DateTime dStDate = Convert.ToDateTime(date);
                if (SW.AccYeatDateCheck(dStDate) == false)
                {
                    TxtDate.Clear();
                    TxtDate.Focus();
                }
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtBearingDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtBearingDate.Text != "")
                {
                    if (TxtBearingDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtBearingDate.Text);
                        TxtBearingDate.Clear();
                        TxtBearingDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);

                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtBearingDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingRs_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtBearingRs.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCess_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtCess.Text), e);
                if (TxtCess.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCess.Text)))
                    {
                        TxtCess.Text = "";
                        TxtCess.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCess_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCess.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtCess.Text)))
                    {
                        TxtCess.Text = "";
                        TxtCess.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCT1OrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCT1OrdNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCT1OrdDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCT1OrdDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, lblhelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    e.Handled = true;
                }
                else
                {
                    int KeyDown = (int)Keys.F1;

                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                        FrmV.Show(this);
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ARE1");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDate_Enter(object sender, EventArgs e)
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

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text != "")
                {
                    string date = TxtDate.Text;
                    DateTime dStDate = Convert.ToDateTime(date);
                    if (SW.AccYeatDateCheck(dStDate) == false)
                    {
                        TxtDate.Clear();
                        TxtDate.Focus();
                    }
                    if (TxtDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDate.Text);
                        TxtDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);

                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            if (TxtDate.Text != "")
            {
                SW.IsDate(TxtDate.Text);
                string date = TxtDate.Text;
                DateTime dStDate = Convert.ToDateTime(date);
                if (SW.AccYeatDateCheck(dStDate) == false)
                {
                    TxtDate.Clear();
                    TxtDate.Focus();
                }
            }
        }

        private void TxtDateTimeRemoval_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDateTimeRemoval_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtEdPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtEdPer.Text)))
                    {
                        TxtEdPer.Text = "";
                        TxtEdPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEdAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtEdAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtEdPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtEdPer.Text), e);
                if (TxtEdPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtEdPer.Text)))
                    {
                        TxtEdPer.Text = "";
                        TxtEdPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNetAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtNetAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtRndAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtRndAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSHCessAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSHCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSHCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtSHCessPer.Text), e);
                if (TxtSHCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSHCessPer.Text)))
                    {
                        TxtSHCessPer.Text = "";
                        TxtSHCessPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSHCessPer_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSHCessPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSHCessPer.Text)))
                    {
                        TxtSHCessPer.Text = "";
                        TxtSHCessPer.Focus();
                    }
                }
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSINo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSINo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSubTotal_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSubTotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDateTimeRemoval_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtDateTimeRemoval.Text = Convert.ToString(SW.SWDateNow());
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}

