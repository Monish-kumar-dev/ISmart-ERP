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
    public partial class FrmExportInvoice : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int _intIncNo, IncNo;
        String StrAction, ErrorResult, TmpInc;
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataRow DRow1, DRow2, DRowFOB;
        DataTable DtAccountDet = new DataTable();
        DataTable DtTaxAllocate = new DataTable();
          String JobcardSelect = "";
          String LState = "", VState = "";
          bool flag, InvoiceStockCheck;
        DataRow DRow8;
        String CurrencyValue = "";
        DataTable dt = new DataTable();
        //bool flag;
      //  private ReportDocument RptOut;
        String CustOrdNo, CustOrdDate, StrOutput, TariffNo = "";
        DataTable DtAllocateFOB = new DataTable();
        //String EdWords, VatWords, NetAmtWords, StrSql;
        //int i;
        //string StrErrorResult;
        //bool blnFlag = false;
        //bool vali = true;
        //bool blnFlag1 = false;
        //bool vali1 = true;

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

        public FrmExportInvoice()
        {
            InitializeComponent();
        }

        private void FrmExportInvoice_Load(object sender, EventArgs e)
        {
            try
            {
                
                SW.SWGridColor(GrdExportInvoice);
                SW.SWRowHeaderNo(GrdExportInvoice);
                SW.SWRowHeaderNocomp(GrdFOB);
                //SW.SWGridColor(GrdExportInvoice1);
                //SW.SWRowHeaderNo(GrdExportInvoice1);
                SW.SWGridColor(GrdBatch);
                SW.SWRowHeaderNo(GrdBatch);
                GrdExportInvoice.Enabled = true;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCustCode.Focus();
                //FillGrid();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                Digit();
                comInvType.Text = "Export";

                DtData1.Columns.Add(new DataColumn("ExportInvoiceNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("FIRNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Rowno", typeof(int)));

                DtData2.Columns.Add(new DataColumn("ExportInvoiceNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BoxNo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("NoPack", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Pack", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData2.Columns.Add(new DataColumn("NetWet", typeof(double)));
                DtData2.Columns.Add(new DataColumn("GrossWet", typeof(double)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PlanNo", typeof(string)));
         
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            DataSet DS = new DataSet();
            DS.Tables.Clear();
            DS = BL.ExportInvselect("", "Fill", TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];

                SW.SWRowHeaderNocomp(GrdExportInvoice1);

                /*  for (int i = 0; i < row; i++)
                  {
                      GrdExportInvoice1.Rows.Add();
                      GrdExportInvoice1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ExportInvoiceNo"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
                      GrdExportInvoice1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                  } */
            }
            else
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];
                GrdExportInvoice1.Refresh();

            }


        }
        private bool ChkInnerQty()
        {
            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataRow DRow1;
            try
            {
                //DTMain.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("WoNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("Qty", typeof(double)));

                for (int i = 0; i < GrdExportInvoice.Rows.Count-1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["WoNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[5].Value);
                   // DRow1["JobCardNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[5].Value);
                    DRow1["PlanNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[2].Value);
                    DRow1["PartNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value);
                    DRow1["Qty"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[13].Value);
                    DTMain.Rows.Add(DRow1);
                }
                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                        {
                            return false;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Jobcard No and Jobcard qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }



        private bool ChkInnerQtyLinq(DataTable DTMain, int i, bool ChkQty)
        {
            var Results = from row in DtData1.AsEnumerable()
                          where ((row.Field<string>("WONo") == DTMain.Rows[i]["WoNo"].ToString()) && (row.Field<string>("PlanNo") == DTMain.Rows[i]["PlanNo"].ToString()) && (row.Field<string>("PartNo") == DTMain.Rows[i]["PartNo"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData1.AsEnumerable()
                              where ((row.Field<string>("WoNo") == DTMain.Rows[i]["WoNo"].ToString())  && (row.Field<string>("PlanNo") == DTMain.Rows[i]["PlanNo"].ToString()) && (row.Field<string>("PartNo") == DTMain.Rows[i]["PartNo"].ToString()))
                              group row by new { DCNo = row.Field<string>("WoNo"),PlanNo = row.Field<string>("PlanNo"), PartCode = row.Field<string>("PartNo") } into grp
                              select new
                              {
                                  DCNo = grp.Key.DCNo,
                                  //PONo = grp.Key.PONo,
                                  PlanNo = grp.Key.PlanNo,
                                  PartCode = grp.Key.PartCode,
                                  JobcardQty = grp.Sum(r => r.Field<double>("Qty"))
                              };


                DataTable Found1 = new DataTable();
                if (newSort.Any())
                {
                    Found1 = Results.CopyToDataTable();
                }
                using (DataTable dt = new DataTable())
                {
                    dt.Columns.Add("WoNo", typeof(string));
                   // dt.Columns.Add("PONo", typeof(string));
                    dt.Columns.Add("PlanNo", typeof(string));
                    dt.Columns.Add("PartNo", typeof(string));
                    dt.Columns.Add("JobcardQty", typeof(double));

                    foreach (var item in newSort)
                    {
                        dt.Rows.Add(item.DCNo,item.PlanNo, item.PartCode, Convert.ToDouble(item.JobcardQty));
                    }

                    if (Convert.ToDouble(DTMain.Rows[i]["Qty"].ToString()) != Convert.ToDouble(dt.Rows[0]["JobcardQty"].ToString()))
                    {
                        int k = i + 1;
                        MessageBox.Show("Jobcard qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkQty = false;
                        return false;
                    }
                }
            }
            else
            {
                int k = i + 1;
                MessageBox.Show("Jobcard No and Jobcard qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;
        }

        private void CodeGen()
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    //_intIncNo = SW.SWGetMaxCode("Tbl_ExportInvHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            //    //TxtInvNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            //    TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //    string str1;
            //    string TmpStr;
            //    SqlConnection con;
            //    con = SW.SwotConnection();
            //    DataSet DS = new DataSet();

            //    str1 = "   select MAX(IncNo) IncNo from viwinvcodegen where LocationCode ='" + TxtLocationcode.Text + "' and AccYear ='" + SWOT_MFG.MdlAuto.StrAccYear + "'";
            //    SqlDataAdapter SDA = new SqlDataAdapter(str1, con);
            //    SDA.Fill(DS, "viwinvcodegen");
            //    if (DS.Tables[0].Rows.Count > 0)
            //    {
            //        TmpStr = DS.Tables[0].Rows[0]["IncNo"].ToString();
            //        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
            //        {
            //            TmpInc = "0001";
            //            String MatNo = "FE" + TmpInc;
            //            TxtInvNo.Text = MatNo.ToString();
            //        }
            //        else
            //        {
            //            TmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
            //            String MatNo1 = "FE" + TmpInc.ToString();
            //            TxtInvNo.Text = MatNo1.ToString();
            //        }
            //    }
            //    con.Close();
            //}

               if (BtnSubmit.Text == "&Submit" && TxtLocationcode.Text != "")
               {
                DataTable dt = new DataTable();
                TxtInvNo.Text = "";
                dt = BL.Invoicesettingscreenselectdt("SelectExportHd", comInvType.Text, TxtLocationcode.Text, CmbType.Text);
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    IncNo = Convert.ToInt32(dt.Rows[0]["InvoiceReSet"].ToString()) + 1;
                        JobcardSelect = dt.Rows[0]["JobcardSelect"].ToString();

                        if (dt.Rows[0]["Stock"].ToString() == "1")
                        {
                            InvoiceStockCheck = true;
                        }
                        else
                        {
                            InvoiceStockCheck = false;
                        }
                        if (dt.Rows[0]["InvoiceMiddle"].ToString() == "3")
                        {

                            TxtInvNo.Text = dt.Rows[0]["InvoicePrefix"].ToString() + Convert.ToString(string.Format("{0:D3}", IncNo) + dt.Rows[0]["InvoiceSuffix"].ToString());
                        }
                        if (dt.Rows[0]["InvoiceMiddle"].ToString() == "4")
                        {

                            TxtInvNo.Text = dt.Rows[0]["InvoicePrefix"].ToString() + Convert.ToString(string.Format("{0:D4}", IncNo) + dt.Rows[0]["InvoiceSuffix"].ToString());
                        }
                        if (dt.Rows[0]["InvoiceMiddle"].ToString() == "5")
                        {

                            TxtInvNo.Text = dt.Rows[0]["InvoicePrefix"].ToString() + Convert.ToString(string.Format("{0:D5}", IncNo) + dt.Rows[0]["InvoiceSuffix"].ToString());
                        }
                        if (dt.Rows[0]["InvoiceMiddle"].ToString() == "6")
                        {

                            TxtInvNo.Text = dt.Rows[0]["InvoicePrefix"].ToString() + Convert.ToString(string.Format("{0:D6}", IncNo) + dt.Rows[0]["InvoiceSuffix"].ToString());
                        }
                    
                    TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                 

               
               }
        //private void CodeGen()
        //{
        //    if (BtnSubmit.Text == "&Submit")
        //    {
        //        //_intIncNo = SW.SWGetMaxCode("Tbl_ExportInvHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
        //        //TxtInvNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
        //        TxtInvDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        //        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        //        string str1;
        //        string TmpStr;
        //        SqlConnection con;
        //        con = SW.SwotConnection();
        //        DataSet DS = new DataSet();
        //        str1 = "select MAX(IncNo) IncNo from ViwInvCodeGen where LocationCode ='" + TxtLocationcode.Text + "' ";
        //        SqlDataAdapter SDA = new SqlDataAdapter(str1, con);
        //        SDA.Fill(DS, "ViwInvCodeGen");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            TmpStr = DS.Tables[0].Rows[0]["IncNo"].ToString();
        //            if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
        //            {
        //                TmpInc = "0001";
        //                String MatNo = "E-" + TmpInc;
        //                TxtInvNo.Text = MatNo.ToString();
        //            }
        //            else
        //            {
        //                TmpInc = Convert.ToString(string.Format("{0:D5}", Convert.ToInt64(TmpStr) + 1));
        //                String MatNo1 = "E-" + TmpInc.ToString();
        //                TxtInvNo.Text = MatNo1.ToString();
        //            }
        //        }
        //        con.Close();
        //    }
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
            else if (StrAction == "Delete")
            {
                StrFlagtype = "Delete";
                InsertTable(StrFlagtype);
            }
        }


        public void DisplayDtFOBTable(String InvoiceNo)
        {
            try
            {
                DataSet DS = new DataSet();
                GrdFOB.Rows.Count = 1;
                DS = BL.Invoiceselect1GST(InvoiceNo, "SelectFOB", "", "", "", "", "", "", "", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {

                    for (int i = 0; i < row; i++)
                    {
                        GrdFOB.Rows.Add();
                        GrdFOB[i + 1, 1] = DS.Tables[0].Rows[i]["DescriptionS"].ToString();
                        GrdFOB[i + 1, 2] = DS.Tables[0].Rows[i]["HSN"].ToString();
                        GrdFOB[i + 1, 3] = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdFOB[i + 1, 4] = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GrdFOB[i + 1, 5] = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdFOB[i + 1, 6] = DS.Tables[0].Rows[i]["Total"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderAutoFill(String Wono)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectWoPendingListforinvoice(Wono, "InvoiceHD");
                if (Dt.Rows.Count > 0)
                {
                    CmbType.Text = Convert.ToString(Dt.Rows[0]["PoType"]);
                    TxtCustCode.Text = Convert.ToString(Dt.Rows[0]["CustomerCode"]);
                    TxtCustName.Text = Convert.ToString(Dt.Rows[0]["CustomerName"]);
                    TxtCustWo.Text = Convert.ToString(Dt.Rows[0]["CustPoNo"]);
                    TxtCustWoDt.Text = Convert.ToString(Dt.Rows[0]["CustPoDate"]);
                    TxtCurrencyVal.Text = Convert.ToString(Dt.Rows[0]["CurrencyValue"]);
                    TxtLocationcode.Text = Convert.ToString(Dt.Rows[0]["LocationCode"]);
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", Convert.ToString(Dt.Rows[0]["LocationCode"]));
                    TxtCurrCode.Text = Convert.ToString(Dt.Rows[0]["CurrencyCode"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayAutoFillDT(String Wono)
        {
            DataSet DS = new DataSet();
            GrdExportInvoice.Rows.Clear();
            DS = BL.Invoiceselect1GST(TxtCustCode.Text, "AutoInvoiceFill", Wono, "", "", "", "", "", "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {


                    DataSet DS2 = new DataSet();
                    //DS2 = BL.SelectInv1GST("", PartNo, wono, Custcode, "", "", "", PlanNo, "", "", "", "", "");
                    DS2 = BL.Invoiceselect1GST(Wono, "AutoplannoFill", Convert.ToString(DS.Tables[0].Rows[i]["PartNo"]), Wono, TxtCustCode.Text, "", "", Convert.ToString(DS.Tables[0].Rows[i]["PlanNo"]), "", "", "", "", "");
                    if (DS2.Tables[0].Rows.Count > 0)
                    {

                        GrdExportInvoice.Rows.Add();
                        GrdExportInvoice.Rows[i].Cells[2].Value = DS2.Tables[0].Rows[i]["PlanNo"].ToString();
                        if (Convert.ToString(DS2.Tables[0].Rows[i]["PlanDate"]).ToString() != "")
                        {
                            GrdExportInvoice.Rows[i].Cells[3].Value = Convert.ToDateTime(DS2.Tables[0].Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[3].Value = "";
                        }
                        GrdExportInvoice.Rows[i].Cells[4].Value = DS2.Tables[0].Rows[i]["ScheduleNo"].ToString();
                        GrdExportInvoice.Rows[i].Cells[5].Value = DS2.Tables[0].Rows[i]["OrderNo"].ToString();
                        String WoDate;
                        WoDate = Convert.ToString(DS2.Tables[0].Rows[i]["OrderDate"].ToString());
                        if (WoDate.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[6].Value = "";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[6].Value = Convert.ToDateTime(WoDate).ToString("dd/MM/yyyy");
                        }
                        GrdExportInvoice.Rows[i].Cells[7].Value = DS2.Tables[0].Rows[i]["PartNo"].ToString();
                        GrdExportInvoice.Rows[i].Cells[8].Value = DS2.Tables[0].Rows[i]["PartName"].ToString();
                        //string Pack = Convert.ToString(DS.Tables[0].Rows[i]["KindPack"].ToString());
                        //if (Pack.ToString() == "")
                        //{
                        //    GrdExportInvoice.Rows[i].Cells[10].Value = "0.00";
                        //}
                        //else
                        //{
                        //    GrdExportInvoice.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["KindPack"].ToString();
                        //}
                        GrdExportInvoice.Rows[i].Cells[12].Value = DS2.Tables[0].Rows[i]["UOM"].ToString();
                        GrdExportInvoice.Rows[i].Cells[13].Value = DS2.Tables[0].Rows[i]["Qty"].ToString();
                        GrdExportInvoice.Rows[i].Cells[16].Selected = true;
                        DataSet DS6 = new DataSet();
                        DS6 = BL.InvoiceData("SelectRate", "", "", Convert.ToString(DS.Tables[0].Rows[i]["PartNo"]), "", 0, 0, "", "", "", Wono);
                        if (DS.Tables[0].Rows.Count > 0)
                        {
                            GrdExportInvoice.Rows[i].Cells[15].Value = Convert.ToDouble(DS6.Tables[0].Rows[0]["Rate"].ToString());
                        }
                        CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                        TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                        TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                        String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                        if (!string.IsNullOrEmpty(CustomerOrdDate))
                        {
                            CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            CustOrdDate = "";
                        }
                        AddCustOrd();
                        SubTotal();
                    }
                }
            }

        }
        public void DisplayHeaderTable(String ExportInvoiceNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.ExportInvselect(ExportInvoiceNo, "SelectHd", "", "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtInvNo.Text = Convert.ToString(ExportInvoiceNo.ToString());
                    CmbType.Text = DS.Tables[0].Rows[0]["Type"].ToString();
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ExportInvoiceDt"]) == "")
                    {
                        TxtInvDt.Text = "";
                    }
                    else
                    {
                        TxtInvDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ExportInvoiceDt"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                    TxtOtherRef.Text = DS.Tables[0].Rows[0]["OtherRef"].ToString();
                    TxtIECNo.Text = DS.Tables[0].Rows[0]["IECNo"].ToString();
                    TxtPreCarriage.Text = DS.Tables[0].Rows[0]["PreCarriage"].ToString();
                    TxtPlaceofReceiptby.Text = DS.Tables[0].Rows[0]["PlacePreCarriage"].ToString();
                    TxtOrigin.Text = DS.Tables[0].Rows[0]["OriginGoods"].ToString();
                    TxtcFD.Text = DS.Tables[0].Rows[0]["CFinalDest"].ToString();
                    CboFlight.Text = DS.Tables[0].Rows[0]["FlightNo"].ToString();
                    TxtPortOFloading.Text = DS.Tables[0].Rows[0]["PortLoad"].ToString();
                    TxtDischarge.Text = DS.Tables[0].Rows[0]["Discharge"].ToString();
                    TxtFinalDestination.Text = DS.Tables[0].Rows[0]["FinalDest"].ToString();
                    TxtARE1No.Text = DS.Tables[0].Rows[0]["FormARENo"].ToString();
                    TxtBoxSize.Text = DS.Tables[0].Rows[0]["BoxSize"].ToString();
                    TxtCustWo.Text = DS.Tables[0].Rows[0]["CustWONo"].ToString();
                    TxtCustWoDt.Text = DS.Tables[0].Rows[0]["CustWoDt"].ToString();
                    comInvType.Text = DS.Tables[0].Rows[0]["InvoiceType"].ToString();
                    TxtCurrencyType.Text = DS.Tables[0].Rows[0]["CurrencyType"].ToString();
                    TxtCurrencyVal.Text = DS.Tables[0].Rows[0]["CurrencyValue"].ToString();
                    TxtNetTot.Text = DS.Tables[0].Rows[0]["NetWeight"].ToString();
                    TxtGrossTotal.Text = DS.Tables[0].Rows[0]["GrossWeight"].ToString();
                    TxtTotalQty.Text = DS.Tables[0].Rows[0]["TotalQty"].ToString();
                    TxtNote.Text = DS.Tables[0].Rows[0]["Note"].ToString();
                    TxtDeliveryTerms.Text = DS.Tables[0].Rows[0]["DeliveryTerms"].ToString();
                    TxtPayments.Text = DS.Tables[0].Rows[0]["Payment"].ToString();
                    TxtFreight.Text = DS.Tables[0].Rows[0]["Freight"].ToString();
                    TxtInsurance.Text = DS.Tables[0].Rows[0]["Insurance"].ToString();
                    TxtTotal.Text = DS.Tables[0].Rows[0]["Total"].ToString();
                    TxtTotRs.Text = DS.Tables[0].Rows[0]["TotalRs"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DeliveryAt"]) != "")
                    {
                        ChkDelivery.Checked = true;
                        TxtDelivery.Text = DS.Tables[0].Rows[0]["DeliveryAt"].ToString();
                    }
                    else
                    {
                        ChkDelivery.Checked = false;
                    }
                    if (DS.Tables[0].Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                        LblReason.Visible = true;
                        TxtReason.Visible = true;
                        CanDPT.Visible = true;
                        ChkCancel.Enabled = false;
                        TxtReason.Enabled = false;
                        CanDPT.Enabled = false;
                    }
                    else
                    {
                        LblReason.Visible = false;
                        TxtReason.Visible = false;
                        ChkCancel.Checked = false;
                        CanDPT.Visible = false;
                        ChkCancel.Enabled = true;
                        TxtReason.Enabled = true;
                        CanDPT.Enabled = true;
                    }
                    TxtLocationcode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", DS.Tables[0].Rows[0]["LocationCode"].ToString());
                    
                    TxtCurrCode.Text = DS.Tables[0].Rows[0]["CurrencyCode"].ToString();
                    txtPackTot.Text = DS.Tables[0].Rows[0]["NOOfPack"].ToString();
                    TxtCGSTAmount.Text = DS.Tables[0].Rows[0]["CGST"].ToString();
                    TxtSGSTAmount.Text = DS.Tables[0].Rows[0]["SGST"].ToString();
                    TxtIgstAmount.Text = DS.Tables[0].Rows[0]["IGST"].ToString();
                    TxtReason.Text = DS.Tables[0].Rows[0]["CancelReason"].ToString();
                    CanDPT.Text = DS.Tables[0].Rows[0]["CancelDate"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplayDtTable(String ExportInvoiceNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.ExportInvselect(ExportInvoiceNo, "SelectDt", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdExportInvoice.Rows.Add();
                        GrdExportInvoice.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DCNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[i]["DCDate"]).ToString() != "")
                        {
                            GrdExportInvoice.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["DCDate"]).ToString("dd/MM/yyyy");
                        }
                     
                        GrdExportInvoice.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PlanNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[i]["PlanDate"]).ToString() != "")
                        {
                            GrdExportInvoice.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[3].Value = "";
                        }
                        GrdExportInvoice.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["SchNo"].ToString();
                        GrdExportInvoice.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["WoNo"].ToString();
                        String WoDate;
                        WoDate = Convert.ToString(DS.Tables[0].Rows[i]["WoDt"].ToString());
                        if (WoDate.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[6].Value = "";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[6].Value = Convert.ToDateTime(WoDate).ToString("dd/MM/yyyy");
                        }
                        GrdExportInvoice.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                        GrdExportInvoice.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GrdExportInvoice.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["MContainNo"].ToString();
                        GrdExportInvoice.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["KindPack"].ToString();
                        string Pack = Convert.ToString(DS.Tables[0].Rows[i]["KindPack"].ToString());
                        if (Pack.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[10].Value = "0.00";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["KindPack"].ToString();
                        }
                        GrdExportInvoice.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["PartDescription"].ToString();
                        GrdExportInvoice.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdExportInvoice.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GrdExportInvoice.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdExportInvoice.Rows[i].Cells[17].Value = DS.Tables[0].Rows[i]["UnitPrice"].ToString();
                        GrdExportInvoice.Rows[i].Cells[18].Value = DS.Tables[0].Rows[i]["TotalAmount"].ToString();
                        GrdExportInvoice.Rows[i].Cells[16].Value = DS.Tables[0].Rows[i]["TotalINR"].ToString();

                        GrdExportInvoice.Rows[i].Cells[23].Value = DS.Tables[0].Rows[i]["InsRate"].ToString();
                        GrdExportInvoice.Rows[i].Cells[24].Value = DS.Tables[0].Rows[i]["InsAmt"].ToString();
                        GrdExportInvoice.Rows[i].Cells[19].Value = DS.Tables[0].Rows[i]["PackRate"].ToString();
                        GrdExportInvoice.Rows[i].Cells[20].Value = DS.Tables[0].Rows[i]["PackAmount"].ToString();
                        GrdExportInvoice.Rows[i].Cells[21].Value = DS.Tables[0].Rows[i]["FrieghtRate"].ToString();
                        GrdExportInvoice.Rows[i].Cells[22].Value = DS.Tables[0].Rows[i]["FrieghtAmount"].ToString();

                      //GrdExportInvoice.Rows[i].Cells[25].Value = DS.Tables[0].Rows[i]["TotalAmount"].ToString();


                        GrdExportInvoice.Rows[i].Cells[25].Value = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                        GrdExportInvoice.Rows[i].Cells[26].Value = DS.Tables[0].Rows[i]["CGSTPer"].ToString();
                        GrdExportInvoice.Rows[i].Cells[27].Value = DS.Tables[0].Rows[i]["CGSTAmount"].ToString();
                        GrdExportInvoice.Rows[i].Cells[28].Value = DS.Tables[0].Rows[i]["SGSTPer"].ToString();
                        GrdExportInvoice.Rows[i].Cells[29].Value = DS.Tables[0].Rows[i]["SGSTAmount"].ToString();
                        GrdExportInvoice.Rows[i].Cells[32].Value = DS.Tables[0].Rows[i]["UGSTPer"].ToString();
                        GrdExportInvoice.Rows[i].Cells[33].Value = DS.Tables[0].Rows[i]["UGSTAmount"].ToString();

                       
                            GrdExportInvoice.Rows[i].Cells[30].Value = DS.Tables[0].Rows[i]["IGSTPer"].ToString();
                        GrdExportInvoice.Rows[i].Cells[31].Value = DS.Tables[0].Rows[i]["IGSTAmount"].ToString();

                        GrdExportInvoice.Rows[i].Cells[34].Value = DS.Tables[0].Rows[i]["CessPer"].ToString();
                        string CESS = Convert.ToString(DS.Tables[0].Rows[i]["CessPer"].ToString());
                        if (CESS.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[34].Value = "0.00";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[34].Value = DS.Tables[0].Rows[i]["CessPer"].ToString();
                        }
                        GrdExportInvoice.Rows[i].Cells[35].Value = DS.Tables[0].Rows[i]["CessAmount"].ToString();

                        GrdExportInvoice.Rows[i].Cells[36].Value = DS.Tables[0].Rows[i]["GrossTotal"].ToString();
                        GrdExportInvoice.Rows[i].Cells[37].Value = DS.Tables[0].Rows[i]["NetTotal"].ToString();
                        GrdExportInvoice.Rows[i].Cells[39].Value = DS.Tables[0].Rows[i]["CT3"].ToString();
                        String CT3Date;
                        CT3Date = Convert.ToString(DS.Tables[0].Rows[i]["CT3Dt"].ToString());
                        if (CT3Date.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[40].Value = "";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[40].Value = Convert.ToDateTime(CT3Date).ToString("dd/MM/yyyy");
                        }
                        String ValidityDate;
                        ValidityDate = Convert.ToString(DS.Tables[0].Rows[i]["ValidityDt"].ToString());
                        if (ValidityDate.ToString() == "")
                        {
                            GrdExportInvoice.Rows[i].Cells[41].Value = "";
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[41].Value = Convert.ToDateTime(ValidityDate).ToString("dd/MM/yyyy");
                        }
                        GrdExportInvoice.Rows[i].Cells[42].Value = DS.Tables[0].Rows[i]["NOOfPack"].ToString();
                        GrdExportInvoice.Rows[i].Cells[44].Value = DS.Tables[0].Rows[i]["PoLineNo"].ToString();
                       
                    }
                   // CallAccountDetails();
                    SubTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public string SWAmtToWord1(string number)
        {
            string temp;
            string rupees, paisa;
            rupees = paisa = string.Empty;
            int decimalPlace, count;
            string hundreds, words;
            hundreds = words = string.Empty;
            string[] places = new string[9];
            places[0] = "Thousand";
            places[2] = "Million";
            places[4] = "Billion";
            places[6] = "Arab";
            places[8] = "Kharab";
            string[] no = number.Split('.');
            decimalPlace = number.IndexOf('.');
            if (decimalPlace > 0)
            {
                temp = no[1].PadLeft(2, '0');
                if (Convert.ToInt16(temp) > 0)
                {
                    paisa = " and " + ConvertTens(temp).Trim() + " cents";
                }
            }
            no[0] = no[0].PadLeft(3, '0');
            hundreds = ConvertHundreds(no[0].Substring(no[0].Length - 3));
            no[0] = no[0].Substring(0, no[0].Length - 3);
            count = 0;
            while (no[0] != string.Empty)
            {
                if (no[0].Length == 1)
                {
                    words = ConvertDigit(no[0]) + " " + places[count] + " " + words;
                    no[0] = no[0].Substring(0, no[0].Length - 1);
                }
                else
                {
                    temp = no[0].Substring(no[0].Length - 2);

                    if (temp.Substring(0, 1) == "0" && temp.Substring(1, 1) == "0")
                    {
                        //words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);
                    }
                    else
                    {
                        words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);

                    }

                }
                count += 2;
            }
            return "USD " + words.Trim() + " " + hundreds.Trim() + paisa + " Only";
        }
        public string SWAmtToWord2(string number)
        {
            string temp;
            string rupees, paisa;
            rupees = paisa = string.Empty;
            int decimalPlace, count;
            string hundreds, words;
            hundreds = words = string.Empty;
            string[] places = new string[9];
            places[0] = "Thousand";
            places[2] = "Million";
            places[4] = "Billion";
            places[6] = "Arab";
            places[8] = "Kharab";
            string[] no = number.Split('.');
            decimalPlace = number.IndexOf('.');
            if (decimalPlace > 0)
            {
                temp = no[1].PadLeft(2, '0');
                if (Convert.ToInt16(temp) > 0)
                {
                    paisa = " and " + ConvertTens(temp).Trim() + " cents";
                }
            }
            no[0] = no[0].PadLeft(3, '0');
            hundreds = ConvertHundreds(no[0].Substring(no[0].Length - 3));
            no[0] = no[0].Substring(0, no[0].Length - 3);
            count = 0;
            while (no[0] != string.Empty)
            {
                if (no[0].Length == 1)
                {
                    words = ConvertDigit(no[0]) + " " + places[count] + " " + words;
                    no[0] = no[0].Substring(0, no[0].Length - 1);
                }
                else
                {
                    temp = no[0].Substring(no[0].Length - 2);

                    if (temp.Substring(0, 1) == "0" && temp.Substring(1, 1) == "0")
                    {
                        //words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);
                    }
                    else
                    {
                        words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);

                    }

                }
                count += 2;
            }
            return "Euro " + words.Trim() + " " + hundreds.Trim() + paisa + " Only";
        }
        
        public static string ConvertHundreds(string value)
        {
            string result = string.Empty;
            if (decimal.Parse(value) == 0)
                return string.Empty;
            value = value.PadRight(3, '0');
            if (int.Parse(value.Substring(0, 1)) != 0)
                result = ConvertDigit(value.Substring(0, 1)) + " Hundred";
            if (int.Parse(value.Substring(1, 1)) != 0)
                result += " " + ConvertTens(value.Substring(1, 2));
            else
                result += " " + ConvertDigit(value.Substring(2, 1));
            return result.Trim();
        }

        public static string ConvertTens(string value)
        {
            string result = string.Empty;
            if (decimal.Parse(value.Substring(0, 1)) == 1)
            {
                switch (int.Parse(value))
                {
                    case 10: result = "Ten"; break;
                    case 11: result = "Eleven"; break;
                    case 12: result = "Twelve"; break;
                    case 13: result = "Thirteen"; break;
                    case 14: result = "Fourteen"; break;
                    case 15: result = "Fifteen"; break;
                    case 16: result = "Sixteen"; break;
                    case 17: result = "Seventeen"; break;
                    case 18: result = "Eighteen"; break;
                    case 19: result = "Nineteen"; break;
                }
            }
            else
            {
                switch (int.Parse(value.Substring(0, 1)))
                {
                    case 2: result = "Twenty"; break;
                    case 3: result = "Thirty"; break;
                    case 4: result = "Forty"; break;
                    case 5: result = "Fifty"; break;
                    case 6: result = "Sixty"; break;
                    case 7: result = "Seventy"; break;
                    case 8: result = "Eighty"; break;
                    case 9: result = "Ninety"; break;
                }
                result += " " + ConvertDigit(value.Substring(1, 1));
            }
            return result.Trim();
        }

        private static string ConvertDigit(string p)
        {
            switch (int.Parse(p))
            {
                case 1: return "One";
                case 2: return "Two";
                case 3: return "Three";
                case 4: return "Four";
                case 5: return "Five";
                case 6: return "Six";
                case 7: return "Seven";
                case 8: return "Eight";
                case 9: return "Nine";
                default: return string.Empty;
            }
        }
        //public void AmtInWords()
        //{
        //    if (TxtCurrencyType.Text == "USD" && TxtTotal.Text != "0.00")
        //    {
        //          string USAmtWord = "";
        //          USAmtWord = SWAmtToWord1(TxtTotal.Text);
        //    }
        //    if (TxtCurrencyType.Text == "EUR" && TxtTotal.Text != "0.00")
        //    {
        //        string USAmtWord = "";
        //        USAmtWord = SWAmtToWord2(TxtTotal.Text);
        //    }
        //    else if (comInvType.Text == "Domestic")
        //    {
        //        string INRAmtWord = "";
        //        if (TxtTotRs.Text != "0.00")
        //        {
        //            INRAmtWord = SW.SWAmtToWord(TxtTotRs.Text);
        //        }
        //    }

          
        //}
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtDataFOB = new DataTable();
           // string com =TxtLocationcode.Text+ TxtInvNo.Text + "/" + TxtAccYear.Text;
            string com = TxtInvNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ExportInvoiceNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DCNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoDt", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MContainNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("KindPack", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("UnitPrice", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalINR", typeof(double)));
            DtData.Columns.Add(new DataColumn("GrossTotal", typeof(double)));
            DtData.Columns.Add(new DataColumn("NetTotal", typeof(double)));
            DtData.Columns.Add(new DataColumn("CT3", typeof(string)));
            DtData.Columns.Add(new DataColumn("CT3Dt", typeof(string)));
            DtData.Columns.Add(new DataColumn("ValidityDt", typeof(string)));

            DtData.Columns.Add(new DataColumn("TaxPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(string)));
          

            DtData.Columns.Add(new DataColumn("IGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGSTPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGSTAmount", typeof(string)));

            DtData.Columns.Add(new DataColumn("CessPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("CessAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNO", typeof(int)));
            DtData.Columns.Add(new DataColumn("NOOfPack", typeof(string)));

                                            
            DtData.Columns.Add(new DataColumn("InsRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("InsAmt", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("FrieghtRate", typeof(int)));
            DtData.Columns.Add(new DataColumn("FrieghtAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotSubTotal", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(string)));


            for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ExportInvoiceNo"] = Convert.ToString(com);
                DRow["DCNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[0].Value);
                DRow["DcDate"] = GrdExportInvoice.Rows[i].Cells[1].Value;
                DRow["PlanNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[2].Value);
                DRow["PlanDate"] = GrdExportInvoice.Rows[i].Cells[3].Value;
                DRow["SchNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[4].Value);
                DRow["WoNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[5].Value);
                DRow["WoDt"] = GrdExportInvoice.Rows[i].Cells[6].Value;// Convert.ToDateTime(GrdExportInvoice.Rows[i].Cells[6].Value).ToString("dd/MM/yyyy");
                DRow["PartNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value);
                DRow["PartName"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[8].Value);
                DRow["MContainNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[9].Value);
                DRow["KindPack"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[10].Value);
                DRow["PartDescription"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[11].Value);
                DRow["UOM"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[12].Value);
                DRow["Qty"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                DRow["Rate"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                DRow["UnitPrice"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value);
                DRow["TotalAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);

                DRow["TotalINR"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);


                DRow["PackRate"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[19].Value);
                DRow["PackAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[20].Value);

               
               
                DRow["FrieghtRate"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[21].Value);
                DRow["FrieghtAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[22].Value);

                DRow["InsRate"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[23].Value);
                DRow["InsAmt"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[24].Value);


                DRow["TaxPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[25].Value);
                DRow["CGSTPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[26].Value);
                DRow["CGSTAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[27].Value);
                DRow["SGSTPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[28].Value);
                DRow["SGSTAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[29].Value);
                DRow["IGSTPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[30].Value);
                DRow["IGSTAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[31].Value);
                DRow["UGSTPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[32].Value);
                DRow["UGSTAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[33].Value);

                DRow["CessPer"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[34].Value);
                DRow["CessAmount"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[35].Value);

                DRow["GrossTotal"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[36].Value);
                DRow["NetTotal"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[37].Value);
                DRow["CT3"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[39].Value);
                DRow["CT3Dt"] = GrdExportInvoice.Rows[i].Cells[40].Value;
                DRow["ValidityDt"] = GrdExportInvoice.Rows[i].Cells[41].Value;


                DRow["NOOfPack"] = GrdExportInvoice.Rows[i].Cells[42].Value;
                DRow["TotSubTotal"] = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[43].Value);
                DRow["PoLineNo"] = Convert.ToString(GrdExportInvoice.Rows[i].Cells[44].Value);
                DRow["SlNO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

        

            int count = 0;
            String DcNO = "";
            if (DtData.Rows.Count > 0)
            {

                for (int i = 0; i < DtData.Rows.Count; i++)
                {
                    if (Convert.ToString(DtData.Rows[i]["DCNo"]) != "")
                    {
                        count += 1;
                        DcNO = DcNO + "," + Convert.ToString(DtData.Rows[i]["DCNo"]);

                    }
                }
            }
            if (ChkCancel.Checked == true && count >= 1)
            {
                MessageBox.Show("In order to reverse the stock you have to cancel the Follwing dc :-) "+DcNO+"", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
         
            string USAmtWord = "", INRAmtWord = "";
            if (TxtCurrCode.Text == "USD" && TxtTotal.Text != "0.00")
            {
                
                USAmtWord = SWAmtToWord1(TxtTotal.Text);
            }
            if (TxtCurrCode.Text == "EUR" && TxtTotal.Text != "0.00")
            {
                
                USAmtWord = SWAmtToWord2(TxtTotal.Text);
            }
            else if (comInvType.Text == "Domestic")
            {              
                if (TxtTotRs.Text != "0.00")
                {
                    INRAmtWord = SW.SWAmtToWord(TxtTotRs.Text);
                }
            }

            
            //if (TxtTotal.Text != "0.00")
            //{
            //    //USAmtWord = SW.SWAmtToWordDollar(TxtTotal.Text);
            //    USAmtWord = SW.SWAmtToWord(TxtTotal.Text);
            //}
            //if (comInvType.Text == "Domestic")
            //{
            //    if (TxtTotRs.Text != "0.00")
            //    {
            //        INRAmtWord = SW.SWAmtToWord(TxtTotRs.Text);
            //    }
            //}

            //String IncNo = TxtInvNo.Text.Substring(3, 4);
         

            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocateFOB = DtDataFOB;
           // DataTable DtAllocate4 = new DataTable();
            //DataTable DtData4 = new DataTable();
            DataRow DRow7;
            DataTable dtaccount = new DataTable();


            dtaccount.Columns.Add(new DataColumn("ByTo", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccCode", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("AccName", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Debit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("Credit", typeof(string)));
            dtaccount.Columns.Add(new DataColumn("SlNo", typeof(string)));


            for (int k = 1; k < GrdAccount.Rows.Count; k++)
            {
                if (Convert.ToString(GrdAccount[k, 1]) != "")
                {
                    DRow7 = dtaccount.NewRow();
                    DRow7["ByTo"] = Convert.ToString(GrdAccount[k, 1]);
                    DRow7["AccCode"] = Convert.ToString(GrdAccount[k, 2]);
                    DRow7["AccName"] = Convert.ToString(GrdAccount[k, 3]);
                    DRow7["Debit"] = Convert.ToString(GrdAccount[k, 4]);
                    DRow7["Credit"] = Convert.ToString(GrdAccount[k, 5]);
                    DRow7["SlNo"] = (k).ToString();
                    dtaccount.Rows.Add(DRow7);
                }
            }

            DataRow DRowFOB = null;

            DtDataFOB.Columns.Add(new DataColumn("ExportInvoiceNo", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("DescriptionS", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("HSN", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtDataFOB.Columns.Add(new DataColumn("Total", typeof(string)));
            DtDataFOB.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdFOB.Rows.Count - 1; i++)
            {
                DRowFOB = DtDataFOB.NewRow();
                DRowFOB["ExportInvoiceNo"] = Convert.ToString(com);
                DRowFOB["DescriptionS"] = GrdFOB[i + 1, 1];
                DRowFOB["HSN"] = Convert.ToString(GrdFOB[i + 1, 2]);
                DRowFOB["UOM"] = Convert.ToString(GrdFOB[i + 1, 3]);
                DRowFOB["Qty"] = Convert.ToString(GrdFOB[i + 1, 4]);
                DRowFOB["Rate"] = Convert.ToDouble(GrdFOB[i + 1, 5]);
                DRowFOB["Total"] = Convert.ToString(GrdFOB[i + 1, 6]);
                DRowFOB["SINO"] = Convert.ToInt32(i + 1);
                DtDataFOB.Rows.Add(DRowFOB);
                DtAllocateFOB = DtDataFOB;

            
            }
          
            string Cncel;
            if (ChkCancel.Checked == true)
            {
                Cncel = "1";
            }
            else
            {
                Cncel = "0";
            }
            string StkChk = "0";
            if (InvoiceStockCheck == true)
            {
                StkChk = "1";
            }
            else
            {
                StkChk = "0";
            }

            DtInsert = BL.ExportInv(com.ToString(), Convert.ToDateTime(TxtInvDt.Text).ToString("dd/MM/yyyy"), IncNo.ToString(), TxtAccYear.Text, TxtCustCode.Text, TxtCustName.Text, TxtOtherRef.Text, TxtIECNo.Text,
            TxtPreCarriage.Text, TxtPlaceofReceiptby.Text, TxtOrigin.Text, TxtcFD.Text, CboFlight.Text, TxtPortOFloading.Text, TxtDischarge.Text, TxtFinalDestination.Text,
            TxtARE1No.Text, TxtBoxSize.Text, TxtCustWo.Text, TxtCustWoDt.Text, comInvType.Text, TxtCurrencyType.Text, TxtCurrencyVal.Text, TxtNetTot.Text, TxtGrossTotal.Text,
            TxtTotalQty.Text, TxtNote.Text, TxtDeliveryTerms.Text, TxtPayments.Text, TxtFreight.Text, TxtInsurance.Text, TxtTotal.Text,TxtTotRs.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, USAmtWord, INRAmtWord, DtAllocate1, TxtDelivery.Text,
            TxtLocationcode.Text, DtAllocate2, CmbType.Text, dtaccount, TxtCurrCode.Text, txtPackTot.Text, TxtCGSTAmount.Text,
            TxtSGSTAmount.Text, TxtIgstAmount.Text, Cncel,
            TxtReason.Text, CanDPT.Text, StkChk,DtAllocateFOB);
            
            DataSet Deletedt = BL.InvoiceData("Del1", "", "", "", "", 0, 0, com.ToString(), "", "", "");
   
            //if (Convert.ToDouble(TxtTotal.Text) > 0)
            //{
            //    string CreditAccount = "0";
            //    string DebitAccount = "0";
            //    string DebitAccountName = "";
            //    string CreditAccountName = "";

            //    for (int i = 1; i < GrdAccount.Rows.Count; i++)
            //    {
            //        string ByTo = GrdAccount.Rows[i][1].ToString();
            //        string AccCode = GrdAccount.Rows[i][2].ToString();
            //        string Debit = GrdAccount.Rows[i][4].ToString();
            //        string Credit = GrdAccount.Rows[i][5].ToString();

            //        for (int j = 1; j <= GrdAccount.Rows.Count - 1; j++)
            //        {
            //            if (CreditAccount == "0")
            //            {
            //                if (GrdAccount.Rows[j][1].ToString() == "TO")
            //                {
            //                    CreditAccount = GrdAccount.Rows[j][2].ToString();
            //                    CreditAccountName = GrdAccount.Rows[j][3].ToString();
            //                }
            //            }
            //        }
            //        for (int j = 1; j <= GrdAccount.Rows.Count - 1; j++)
            //        {
            //            if (DebitAccount == "0")
            //            {
            //                if (GrdAccount.Rows[j][1].ToString() == "BY")
            //                {
            //                    DebitAccount = GrdAccount.Rows[j][2].ToString();
            //                    DebitAccountName = GrdAccount.Rows[j][3].ToString();
            //                }
            //            }
            //        }

            //        string AccountCode = GrdAccount.Rows[i][2].ToString();
            //        Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i][4].ToString());
            //        String salHead = "", Narration;
            //        if (i == 1)
            //        {
            //            salHead = AccountCode;
            //        }
            //        Narration = "Invoice";
            //        DataTable dtTrans = new DataTable();

            //        if (ByTo == "TO")
            //        {
            //            dtTrans = BL.GACTransaction(com.ToString(), TxtInvDt.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GS", "BY", MdlAuto.StrAccYear, "", TxtInvDt.Text, "0", DebitAccount, "", "", "Insert", "");
            //        }
            //        if (ByTo == "BY")
            //        {
            //            dtTrans = BL.GACTransaction(com.ToString(), TxtInvDt.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GS", "BY", MdlAuto.StrAccYear, "", TxtInvDt.Text, "0", CreditAccount, "", "", "Insert", "");
            //        }
            //    }
            //}

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                

                 if (StrAction == "Save")
                 {
                     string strInsert = string.Empty;
                     string strInvoice = string.Empty;
                     string strIrnno = string.Empty;
                     //strInsert = "Insert";

                     strInsert = "GenInvoiceIRN";

                     // strInsert = @"""Insert""";
                     strInvoice = com.ToString();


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

                 if (StrAction == "Update")
                 {
                     string strInsert = string.Empty;
                     string strInvoice = string.Empty;
                     string strIrnno = string.Empty;
                     //strInsert = "Insert";
                     if (ChkCancel.Checked == true)
                     {
                         strInsert = "CancelInvIRN";

                         // strInsert = @"""Insert""";
                         strInvoice = com.ToString();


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
                 }
                 if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                 {
                     string strFormula = "({Tbl_ExportInvHd.ExportInvoiceNo} = '" + com.ToString() + "')";
                     FrmRptView frmrep1 = new FrmRptView("Reports\\ExportInvoice.rpt", strFormula, "all", "", "", 0, "");
                     frmrep1.Show();

                 }
               //'Need to Call for Eway bill
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtDataFOB.Rows.Clear();
                GrdBatch.Rows.Clear();
                GrdPack.Rows.Clear();
                GrdAccount.Rows.Count = 1; 
                GrdAccount.Rows.Count = 2;
                GrdFOB.Rows.Count = 1;
                GrdFOB.Rows.Count = 2; 
                GrdExportInvoice.Rows.Clear(); 
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                comInvType.Text = "Export";
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void CallAccountDetails()
        {

            if (DtAccountDet.Columns.Count == 0)
            {
                DtAccountDet.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("MainGroup", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("AccName", typeof(string)));
                DtAccountDet.Columns.Add(new DataColumn("Value", typeof(double)));
            }

            if (Convert.ToDouble(TxtTotal.Text) > 0)
            {
                GrdAccount.Rows.Count = 1;
                DtAccountDet.Rows.Clear();
                double amount = 0;

                double NetAmt = 0.00, RndAmt = 0.00, RoundAmount = 0.00;
                string Flag = "";
                NetAmt = Convert.ToDouble(TxtNetTot.Text);
                RndAmt = Convert.ToDouble(TxtTotal.Text);

                if (NetAmt < RndAmt && RndAmt != 0)
                {
                    RoundAmount = RndAmt - NetAmt;
                    Flag = "TO";
                }
                else if (NetAmt > RndAmt && RndAmt != 0)
                {
                    RoundAmount = NetAmt - RndAmt;
                    Flag = "BY";
                }

                GrdAccount.Rows.Add();
                GrdAccount[GrdAccount.Rows.Count - 1, 1] = "BY";
                if (TxtCustCode.Text == "C002")
                {
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "C001";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text);
                }
                else
                {
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = TxtCustCode.Text;
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = TxtCustName.Text;
                }
                GrdAccount[GrdAccount.Rows.Count - 1, 4] = Convert.ToDouble(TxtTotal.Text);
                GrdAccount[GrdAccount.Rows.Count - 1, 5] = "0.00";

                string Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00001", "AccYear", TxtAccYear.Text);
                //for (int i = 1; i < GridInvoice.Rows.Count; i++)
                //{
                //    if (!string.IsNullOrEmpty(Convert.ToString(GridInvoice[i, 9])))
                //    {
                //        amount += Convert.ToDouble(GridInvoice[i, 17]);
                //    }
                //}
                /*if (CboInvType.Text != "Service")
                {
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00001";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Math.Round(Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtFreight.Text), 2);
                }
                else
                {
                    //if (Convert.ToDouble(TxtPackAmt.Text) > 0)
                    //{
                    //    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00004", "AccYear", TxtAccYear.Text);
                    //    GrdAccount.Rows.Add();
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00004";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    //    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Convert.ToDouble(TxtPackAmt.Text);
                    //}

                    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00002", "AccYear", TxtAccYear.Text);
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00002";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                    GrdAccount[GrdAccount.Rows.Count - 1, 5] = Math.Round(Convert.ToDouble(TxtSubTot.Text) + Convert.ToDouble(TxtOtherCharges.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtFreight.Text), 2);
                }*/

                ///Product based Ledger Code
                ///

                for (int l = 0; l < GrdExportInvoice.Rows.Count-1; l++)
                {
                    String AccCode = "";
                    DRow8 = DtAccountDet.NewRow();

                    AccCode = SW.SWGet_Name("AccountLedger", "Tbl_ItemHd", "ItemCode",Convert.ToString(GrdExportInvoice.Rows[l].Cells[7].Value));
                    if (!string.IsNullOrEmpty(AccCode))
                    {
                        DRow8["AccCode"] = AccCode;
                    }
                    else
                    {
                        MessageBox.Show("Please Map the Account Ledger For This Particular Item in Item Master : '" + Convert.ToDouble(GrdExportInvoice.Rows[l].Cells[7].Value).ToString() + "'", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    DRow8["ProductCode"] = "";
                    DRow8["AccName"] = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccYear.Text);
                    DRow8["Value"] = Convert.ToDouble(GrdExportInvoice.Rows[l].Cells[18].Value).ToString();
                    DtAccountDet.Rows.Add(DRow8);
                }

                /*  GrdAccount.Rows.Add();
                  GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                  if (!string.IsNullOrEmpty(SW.SWGet_Name("AccountLedger", "Tbl_ItemHd", "ItemCode", GridInvoice[l, "PartNo"].ToString())))
                  {
                      GrdAccount[GrdAccount.Rows.Count - 1, 2] = SW.SWGet_Name("AccountLedger", "Tbl_ItemHd", "ItemCode", GridInvoice[l, "PartNo"].ToString());
                  }
                  else
                  {
                      MessageBox.Show("Please Map the Account Ledger For This Particular Item in Item Master : '" + GridInvoice[l, "PartNo"].ToString() + "'", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                      return;
                  }
                  GrdAccount[GrdAccount.Rows.Count - 1, 3] = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", GrdAccount[GrdAccount.Rows.Count - 1, 2].ToString(), "AccYear", TxtAccYear.Text);
                  GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                  GrdAccount[GrdAccount.Rows.Count - 1, 5] = GridInvoice[l, "Amount"].ToString();    */

                if (RoundAmount > 0)
                {
                    Accname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", "A00025", "AccYear", TxtAccYear.Text);
                    GrdAccount.Rows.Add();
                    GrdAccount[GrdAccount.Rows.Count - 1, 1] = Flag;
                    GrdAccount[GrdAccount.Rows.Count - 1, 2] = "A00025";
                    GrdAccount[GrdAccount.Rows.Count - 1, 3] = Accname;
                    if (Flag == "BY")
                    {
                        GrdAccount[GrdAccount.Rows.Count - 1, 4] = RoundAmount.ToString("0.00");
                    }
                    else
                    {
                        GrdAccount[GrdAccount.Rows.Count - 1, 5] = RoundAmount.ToString("0.00");
                    }
                }

                //for (int i = 1; i < GrdTaxDetails.Rows.Count; i++)
                //{
                //    string Acccode = SW.SWGet_Name("AccCode1", "tbl_Taxmaster", "TaxCode", Convert.ToString(GrdTaxDetails[i, 1]));
                //    if (Acccode == "")
                //    {
                //        Acccode = " ";
                //    }
                //    DRow8 = DtAccountDet.NewRow();
                //    DRow8["ProductCode"] = "";
                //    DRow8["AccCode"] = Acccode;
                //    DRow8["AccName"] = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", Acccode, "AccYear", TxtAccYear.Text);
                //    DRow8["Value"] = Convert.ToDouble(GrdTaxDetails[i, 3]);
                //    DtAccountDet.Rows.Add(DRow8);
                //}
                /* if (Convert.ToDouble(txtTcsAmount.Text) > 0)
                 {
                     string Acccode = SW.SWGet_Name("AccCode1", "tbl_Taxmaster", "TaxCode", TxtTcsAccCode.Text);
                     DRow8 = DtAccountDet.NewRow();
                     DRow8["ProductCode"] = "";
                     DRow8["AccCode"] = Acccode;
                     DRow8["AccName"] = SW.SWGet_NameTwo("AccName", "tbl_account", "AccCode", Acccode, "AccYear", TxtAccYear.Text);
                     DRow8["Value"] = Convert.ToDouble(txtTcsAmount.Text);
                     DtAccountDet.Rows.Add(DRow8);
                 }*/


                var Results = from row in DtAccountDet.AsEnumerable()
                              select row;

                DataTable Found = new DataTable();
                if (Results.Any())
                {
                    Found = Results.CopyToDataTable();
                }

                if (Found.Rows.Count > 0)
                {
                    var newSort = from row in DtAccountDet.AsEnumerable()
                                  group row by new { AccCode = row.Field<string>("AccCode"), AccName = row.Field<string>("AccName") } into grp
                                  select new
                                  {
                                      AccCode = grp.Key.AccCode,
                                      AccName = grp.Key.AccName,
                                      Value = grp.Sum(r => r.Field<double>("Value"))
                                  };
                    foreach (var Account in newSort)
                    {
                        GrdAccount.Rows.Add();
                        GrdAccount[GrdAccount.Rows.Count - 1, 1] = "TO";
                        GrdAccount[GrdAccount.Rows.Count - 1, 2] = Account.AccCode;
                        GrdAccount[GrdAccount.Rows.Count - 1, 3] = Account.AccName;
                        GrdAccount[GrdAccount.Rows.Count - 1, 4] = "0";
                        GrdAccount[GrdAccount.Rows.Count - 1, 5] = Account.Value;
                    }
                }

                Double TotalDebit = 0.00, TotalCredit = 0.00;
                for (int i = 1; i < GrdAccount.Rows.Count; i++)
                {
                    if (Convert.ToString(GrdAccount[i, 4]) == "")
                    {
                        GrdAccount[i, 4] = 0.00;
                    }
                    if (Convert.ToString(GrdAccount[i, 5]) == "")
                    {
                        GrdAccount[i, 5] = 0.00;
                    }
                    TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount[i, 4]);
                    TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount[i, 5]);
                }
                TxtTotalDebit.Text = TotalDebit.ToString();
                TxtTotalCredit.Text = TotalCredit.ToString();
                SW.SWRowHeaderNocomp(GrdAccount);
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    //if (CmbType.Text == "Manufacturing")
                    //{
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    //}
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                }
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
                SW.VisibleF1Hlp(lbls3, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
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

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        //if (CmbType.Text == "Manufacturing")
                        //{
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        //}
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                }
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
                if (CmbType.Text != "")
                {
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        //if (CmbType.Text == "Manufacturing")
                        //{
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                       // }
                    }
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                        
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Invoice":
                        SW.SWComSearch("select Distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName from Tbl_ExportInvHd where ExportInvoiceDt between CONVERT(Datetime,'" + TxtFrom.Text + "', 103)  and CONVERT(Datetime,'" + TxtTo.Text + "', 103)", "Invoice", "ExportInvoiceNo", "ExportInvoiceDt", this, "", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustCode,CustName from ViwSchInvBal", "Customer", "CustCode", "CustName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Schedule":
                        SW.SWComSearch("select SchNo,PONo,PODt,PartCode,PartName,Qty,UOM From ViwSchInvBal where CustCode='" + TxtCustCode.Text + "'", "Schedule", "SchNo", "PONo", this, "where", "Schedule No", "PO No ", "Desc", "PODt", "PO Date", "PartCode", "Part No", "PartName", "Part Name", "Qty", "Qty", "UOM", "UOM", "", 0, "");
                        break;

                    case "Plan":
                        SW.SWComSearch("select a.PlanNo,a.ScheduleNo,a.OrderNo,a.PartNo,a.PartName,a.Qty,a.UOM From ViwPlanInvBal a,Tbl_CustPo1Hd b where a.OrderNo=b.WoNo  and b.TypeofMode='Export' and a.CustomerCode='" + TxtCustCode.Text + "'", "Plan", "a.PlanNo", "a.ScheduleNo", this, "where", "Plan No", "Schedule No ", "Desc", "a.OrderNo", "PO No", "a.PartNo", "Part No", "a.PartName", "Part Name", "a.Qty", "Qty", "a.UOM", "UOM", "", 0, "");
                        break;

                    case "DC":
                        SW.SWComSearch("Select a.DcNo,a.PlanNo,a.WoNo,a.PartCode,a.Partname,a.Qty,a.PoLineNo from ViwDcExtBal a,Tbl_DcHd b  where a.DcNo=b.DcNo and b.ChkResult=0 and a.CustomerCode='" + TxtCustCode.Text + "'", "DC", "a.DcNo", "a.PlanNo", this, "where", "Dc No", "Plan No ", "Desc", "a.WoNo", "PO No", "a.PartCode", "Part No", "a.PartName", "Part Name", "a.Qty", "Qty", "a.PoLineNo", "Po Line No", "", 0, "");
                        break;

                    case "Jobcard":
                        SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,c.ItemName,a.Quantity,a.FIRNo from Tbl_FinalStock a,Tbl_ItemHd c where a.ItemCode=c.ItemCode and a.Quantity>0 and a.ItemCode='" + Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value) + "'", "Jobcard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Part No", "Desc", "c.ItemName", "Part Name", "a.Quantity", "Quantity", "a.FIRNo", "FIR No", "", "", "", "", "", 0, "");
                        break;
                    case "Scrap":
                        SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo,UOM from  Tbl_ItemHd where Category ='Scrap'", "Scrap", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer Part No", "UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Service":
                        SW.SWComSearch("select a.ItemCode,a.ItemName,b.CustomerPartNo,b.UOM from Tbl_CustItemDt a ,Tbl_Itemhd b where a.Itemcode=b.Itemcode and a.CustomerCode ='" + TxtCustCode.Text + "'", "Service", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.CustomerPartNo", "Customer Part No", "a.UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Currency":
                        SW.SWComSearch("select distinct CurrencyCode,CurrencyValue from Tbl_CurrencyMaster", "Currency", "CurrencyCode", "CurrencyValue", this, "", "Currency Code", "Currency Value", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "AccountCode":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account", "AccountCode", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "UOM":
                        SW.SWComSearch("SELECT distinct UOMCode,UOMName FROM Tbl_Uom", "UOM", "UOMCode", "UOMName", this, "", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Invoice":
                        TxtSInvoice.Text = FrmView.listvar;
                        break;
                    case"Currency":
                        TxtCurrencyName.Text = FrmView.listvar;
                        TxtCurrCode.Text = FrmView.listvar;
                        TxtCurrencyVal.Text = FrmView.ListSubVar;
                        break;
                    case "AccountCode":
                        if (SW.SWFlexGridCheckReapted(GrdAccount, FrmView.listvar,2))
                        {
                            int RowCount1 = GrdAccount.Rows.Count;
                            GrdAccount[RowCount1 - 1, 2] = FrmView.listvar;
                            GrdAccount[RowCount1 - 1, 3] = FrmView.ListSubVar;
                            
                        }
                        else
                        {
                            MessageBox.Show("Accont Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "UOM":

                        int RowCount4 = GrdExportInvoice.Rows.Count;
                        GrdExportInvoice.CurrentRow.Cells[12].Value = FrmView.listvar;
                        
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;

                        if (TxtLocationcode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationcode.Text).ToUpper();
                        }
                        if (TxtCustCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text).ToUpper();
                        }
                        break;

                    case "Location":
                        TxtLocationcode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationcode.Text).ToUpper();
                        if (TxtCustCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text).ToUpper();
                        }
                        CodeGen();
                        break;

                    case "Schedule":
                        int RowCount = GrdExportInvoice.RowCount;
                        if ((GrdExportInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar2, 4, 5, 7))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = (Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy"));
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar5;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Selected = true;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Value = SW.SWGetTblFld("Rate", "ViwSchInvBal", "SchNo", FrmView.listvar, "PONO", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                                //CustOrdNo = SW.SWGetTblFld("CustPONo", "Tbl_CustPo1Hd", "WoNo", FrmView.listvar, "PONo", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                                //String CustomerOrdDate = SW.SWGetTblFld("CustPODt", "Tbl_CustPo1Hd", "SchNo", FrmView.listvar, "PONo", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                                if (CurrencyValue == "Yes")
                                {
                                    CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                    TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar);
                                    TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    // newly addded HEMADEVI A
                                    TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    TxtCurrencyVal.ReadOnly = true;
                                    //
                                    String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                    if (!string.IsNullOrEmpty(CustomerOrdDate))
                                    {
                                        CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                    }
                                    else
                                    {
                                        CustOrdDate = "";
                                    }
                                    AddCustOrd();
                                    SubTotal();
                                   
                                }
                                else
                                {
                                    CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                    TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                                    TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                    if (!string.IsNullOrEmpty(CustomerOrdDate))
                                    {
                                        CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                    }
                                    else
                                    {
                                        CustOrdDate = "";
                                    }
                                    AddCustOrd();
                                    SubTotal();
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Schedule No and Part No are Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar1, FrmView.ListSubVar2, 4, 6, 7))
                            {
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = (Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy"));
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar5;                
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Selected = true;                              
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Value = SW.SWGetTblFld("Rate", "ViwSchInvBal", "SchNo", FrmView.listvar, "PONO", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                                //CustOrdNo = SW.SWGetTblFld("CustPONo", "ViwSchInvBal", "SchNo", FrmView.listvar, "PONo", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                                //String CustomerOrdDate = SW.SWGetTblFld("CustPODt", "ViwSchInvBal", "SchNo", FrmView.listvar, "PONo", FrmView.ListSubVar, "PartCode", FrmView.ListSubVar2);
                               CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                               if (CurrencyValue == "Yes")
                               {
                                   CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                   TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar);
                                   TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                   // newly addded HEMADEVI A
                                   TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                   TxtCurrencyVal.ReadOnly = true;
                                   //
                                   String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                   if (!string.IsNullOrEmpty(CustomerOrdDate))
                                   {
                                       CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                   }
                                   else
                                   {
                                       CustOrdDate = "";
                                   }
                                   AddCustOrd();
                                   SubTotal();
                               }
                               else
                               {
                                   CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                   TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar);
                                   TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                   String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar, "", "", "", "");
                                   if (!string.IsNullOrEmpty(CustomerOrdDate))
                                   {
                                       CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                   }
                                   else
                                   {
                                       CustOrdDate = "";
                                   }
                                   AddCustOrd();
                                   SubTotal();
                               }

                              //  CallAccountDetails();
                            }
                            else
                            {
                                MessageBox.Show("This Schedule No and Part No are Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Plan":
                        RowCount = GrdExportInvoice.RowCount;
                        if ((GrdExportInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar2, 2, 4, 7))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(SW.SWGetTblFld("PlanDate", "ViwPlanInvBal", "PlanNo", FrmView.listvar, "", "", "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = Convert.ToDateTime(SW.SWGetTblFld("OrderDate", "ViwPlanInvBal", "PlanNo", FrmView.listvar, "OrderNo", FrmView.ListSubVar1, "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[10].Value = "0.00";
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar5;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[16].Selected = true;
                                DataSet DS = new DataSet();
                                DS = BL.InvoiceData("SelectRate", "", "", Convert.ToString(FrmView.ListSubVar2),"",0, 0, "", "", "", Convert.ToString(FrmView.ListSubVar1));
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    GrdExportInvoice.Rows[RowCount - 1].Cells[15].Value = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                                }
                                CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                                TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                // newly addded HEMADEVI A Kusakabeindia
                                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                                if (CurrencyValue == "Yes")
                                {
                                    TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    TxtCurrencyVal.ReadOnly = true;
                                }

                                String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                if (!string.IsNullOrEmpty(CustomerOrdDate))
                                {
                                    CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    CustOrdDate = "";
                                }
                                AddCustOrd();
                                SubTotal();
                               // CallAccountDetails();
                               

                            }
                            else
                            {
                                MessageBox.Show("This Plan No Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar2, 2, 4, 7))
                            {
                                GrdExportInvoice.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(SW.SWGetTblFld("PlanDate", "ViwPlanInvBal", "PlanNo", FrmView.listvar, "", "", "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = Convert.ToDateTime(SW.SWGetTblFld("OrderDate", "ViwPlanInvBal", "PlanNo", FrmView.listvar, "OrderNo", FrmView.ListSubVar1, "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[10].Value = "0.00";
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar5;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Selected = true;
                                DataSet DS = new DataSet();
                               
                                DS = BL.InvoiceData("SelectRate", "", "", Convert.ToString(FrmView.ListSubVar2), "", 0, 0, "", "", "", Convert.ToString(FrmView.ListSubVar1));
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    GrdExportInvoice.CurrentRow.Cells[15].Value = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                                }
                                CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                                TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                // newly addded HEMADEVI A Kusakabeindia
                                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                                if (CurrencyValue == "Yes")
                                {
                                    TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    TxtCurrencyVal.ReadOnly = true;
                                }

                                String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                if (!string.IsNullOrEmpty(CustomerOrdDate))
                                {
                                    CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    CustOrdDate = "";
                                }
                                AddCustOrd();
                                SubTotal();
                              //  CallAccountDetails();


                            }
                            else
                            {
                                MessageBox.Show("This Plan No Already Exist", SW.strCompanyName);
                            }
                        }
                        break;



                    case "DC":

                        DCDisplayJobCard(FrmView.listvar,FrmView.ListSubVar2, "CallFill");
                        ///DCDisplayPack(FrmView.listvar, FrmView.ListSubVar2 "SelectPack");
                        RowCount = GrdExportInvoice.RowCount;
                        if ((GrdExportInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            ///if (SW.SWFlexGridCheckReaptedFour(GrdExportInvoice, FrmView.listvar, 0, FrmView.ListSubVar, 2, FrmView.ListSubVar2, 7, FrmView.ListSubVar5, 37))
                            if (SW.SWGridCheckReaptedFour(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar2, FrmView.ListSubVar5, 0, 2, 7, 37))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(SW.SWGetTblFld("DcDt", "ViwDcExtBal", "DcNo", FrmView.listvar, "", "", "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(SW.SWGetTblFld("PlanDate", "ViwDcExtBal", "DcNo", FrmView.listvar, "PlanNo", FrmView.ListSubVar, "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_NameThree("ScheduleNo", "Tbl_DespatchPlanDt", "PlanNo", FrmView.ListSubVar, "WoNo", FrmView.ListSubVar1, "", "");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = Convert.ToDateTime(SW.SWGetTblFld("WoDate", "ViwDcExtBal", "PlanNo", FrmView.ListSubVar, "WoNo", FrmView.ListSubVar1, "DcNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[10].Value = "0.00";
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[44].Value = FrmView.ListSubVar5;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = SW.SWGet_Name("UOM", "ViwDcExtBal", "DcNo", FrmView.listvar);
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Selected = true;
                                DataSet DS = new DataSet();
                                DS = BL.InvoiceData("SelectRate", "", "", Convert.ToString(FrmView.ListSubVar2), "", 0, 0, "", "", "", Convert.ToString(FrmView.ListSubVar1));
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    GrdExportInvoice.Rows[RowCount - 1].Cells[15].Value = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                                }
                                TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                                TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                // newly addded HEMADEVI A Kusakabeindia
                                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                                if (CurrencyValue == "Yes")
                                {
                                    TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    TxtCurrencyVal.ReadOnly = true;
                                }

                                CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                if (!string.IsNullOrEmpty(CustomerOrdDate))
                                {
                                    CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    CustOrdDate = "";
                                }
                                AddCustOrd();
                                SubTotal();
                            //    CallAccountDetails();
                                //DCDisplayJobCard(FrmViewNew.listvar, "CallFill");
                                //DtData1 = BL.ExportInvdelete(Convert.ToString(FrmView.listvar), "CallFill", Convert.ToString(FrmView.ListSubVar2), Convert.ToString(RowCount - 1));
                                //if (DtData1.Rows.Count > 0)
                                //{
                                //    FillInnerGrid2(DtData1, "DtData1");
                                //    QuantityCal();
                                //}
                                
                            }
                            else
                            {
                                MessageBox.Show("This DC No Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedFour(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar2, FrmView.ListSubVar5, 0, 2, 7, 37))
                            {
                                GrdExportInvoice.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(SW.SWGetTblFld("DcDt", "ViwDcInvBal", "DcNo", FrmView.listvar, "", "", "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(SW.SWGetTblFld("PlanDate", "ViwDcInvBal", "DcNo", FrmView.listvar, "PlanNo", FrmView.ListSubVar, "", "")).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_NameThree("ScheduleNo", "Tbl_DespatchPlanDt", "PlanNo", FrmViewNew.ListSubVar, "WoNo", FrmViewNew.ListSubVar1, "", "");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[6].Value = Convert.ToDateTime(SW.SWGetTblFld("WoDate", "ViwDcInvBal", "PlanNo", FrmView.ListSubVar, "WoNo", FrmView.ListSubVar1, "DcNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[10].Value = "0.00";
                                GrdExportInvoice.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar4;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = SW.SWGet_Name("UOM", "ViwDcExtBal", "DcNo", FrmView.listvar);
                                GrdExportInvoice.Rows[RowCount - 1].Cells[44].Value = FrmView.ListSubVar5;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[15].Selected = true;
                                DataSet DS = new DataSet();

                                DS = BL.InvoiceData("SelectRate", "", "", Convert.ToString(FrmView.ListSubVar2), "", 0, 0, "", "", "", Convert.ToString(FrmView.ListSubVar1));
                                if (DS.Tables[0].Rows.Count > 0)
                                {
                                    GrdExportInvoice.CurrentRow.Cells[15].Value = Convert.ToDouble(DS.Tables[0].Rows[0]["Rate"].ToString());
                                }
                                CustOrdNo = SW.SWGetTblFld("CustPoNo", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                TxtCurrCode.Text = SW.SWGet_Name("CurrencyCode", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1);
                                TxtCurrencyName.Text = SW.SWGetTblFld("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");

                                // newly addded HEMADEVI A Kusakabeindia
                                CurrencyValue = SW.SWGet_Name("CurrencyValue", "Tbl_SalesSettingScreen", "CurrencyValue", "Yes");
                                if (CurrencyValue == "Yes")
                                {
                                    TxtCurrencyVal.Text = SW.SWGetTblFld("CurrencyValue", "Tbl_CurrencyMaster", "CurrencyCode", TxtCurrCode.Text, "", "", "", "");
                                    TxtCurrencyVal.ReadOnly = true;
                                }

                                String CustomerOrdDate = SW.SWGetTblFld("CustPoDate", "Tbl_CustPo1Hd", "WoNo", FrmView.ListSubVar1, "", "", "", "");
                                if (!string.IsNullOrEmpty(CustomerOrdDate))
                                {
                                    CustOrdDate = Convert.ToDateTime(CustomerOrdDate).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    CustOrdDate = "";
                                }
                                AddCustOrd();
                                SubTotal();
                            //    CallAccountDetails();
                                //DtData1 = BL.ExportInvdelete(Convert.ToString(FrmView.listvar), "CallFill", Convert.ToString(FrmView.ListSubVar2), Convert.ToString(RowCount - 1));
                                //if (DtData1.Rows.Count > 0)
                                //{
                                //    FillInnerGrid2(DtData1, "DtData1");
                                //    QuantityCal();
                                //}

                            }
                            else
                            {
                                MessageBox.Show("This DC No Already Exist", SW.strCompanyName);
                            }
                        }
                        break;


                    case "Jobcard":
                        GrdBatch.Rows.Add();
                        RowCount = GrdBatch.RowCount;
                        GrdBatch.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                        GrdBatch.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar2;
                        GrdBatch.Rows[RowCount - 2].Cells[2].Value = FrmView.ListSubVar3;
                        break;

                    case "Deliveryat": 
                        string a = FrmView.listvar + "," + FrmView.ListSubVar + "," + FrmView.ListSubVar1 + "," + FrmView.ListSubVar2;
                        TxtDelivery.Text = a;
                        break;
                    case "Scrap":
                        RowCount = GrdExportInvoice.RowCount;
                        if ((GrdExportInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdExportInvoice,FrmView.listvar, FrmView.ListSubVar,7, 8))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;                               
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;                        
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar2;
                                                

                            }
                            else
                            {
                                MessageBox.Show("This Part No Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                           
                            if (SW.SWGridCheckReaptedTwo(GrdExportInvoice,FrmView.listvar, FrmView.ListSubVar,7, 8))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;                               
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;                        
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar2;
                                                

                            }
                            else
                            {
                                MessageBox.Show("This Part No Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Service":
                        RowCount = GrdExportInvoice.RowCount;
                        if ((GrdExportInvoice.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, 7, 8))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar2;


                            }
                            else
                            {
                                MessageBox.Show("This Part No Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {

                            if (SW.SWGridCheckReaptedTwo(GrdExportInvoice, FrmView.listvar, FrmView.ListSubVar, 7, 8))
                            {
                                RowCount = GrdExportInvoice.RowCount;
                                GrdExportInvoice.Rows.Add();
                                GrdExportInvoice.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;
                                GrdExportInvoice.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar2;


                            }
                            else
                            {
                                MessageBox.Show("This Part No Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DCDisplayJobCard(String DCNo,String PartNo, String Type)
        {
     
            try
            {
                DataTable Dt = new DataTable();
                Type = "CallFill";
                String com1 = TxtInvNo.Text;
                Dt = BL.ExportInvdelete(DCNo, Type, PartNo, com1);

                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    DRow1 = DtData1.NewRow();


                    DRow1["ExportInvoiceNo"] = Convert.ToString(Dt.Rows[i]["ExportInvoiceNo"].ToString());
                    //  DRow1["DCNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                    DRow1["PoLineNo"] = Convert.ToString(Dt.Rows[i]["PoLineNo"].ToString());
                    DRow1["PlanNo"] = Convert.ToString(Dt.Rows[i]["PlanNo"].ToString());
                    DRow1["WoNo"] = Convert.ToString(Dt.Rows[i]["WoNo"].ToString());
                    DRow1["PartNo"] = Convert.ToString(Dt.Rows[i]["PartNo"].ToString());
                    DRow1["JobCardNo"] = Convert.ToString(Dt.Rows[i]["JobCardNo"].ToString());
                    DRow1["Qty"] = Convert.ToString(Dt.Rows[i]["Qty"].ToString());
                    DRow1["FIRNo"] = Convert.ToString(Dt.Rows[i]["FIRNo"].ToString());
                    DRow1["SINO"] = Convert.ToInt32(Dt.Rows[i]["SINO"]);
                    DRow1["Rowno"] = Convert.ToInt32(Dt.Rows[i]["Rowno"]);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                FillInnerGrid2(DtData1, "DtData1");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddCustOrd()
        {
            if (TxtCustWo.Text == "")
            {
                TxtCustWo.Text = SW.DuplicateFilter(CustOrdNo);
            }
            else
            {
                String CustOrd;
                CustOrd = TxtCustWo.Text + Environment.NewLine + CustOrdNo.ToString();
                TxtCustWo.Text = SW.DuplicateFilter(CustOrd);
                TxtCustWo.Text = string.Join(Environment.NewLine, TxtCustWo.Lines.Distinct());
            }
            if (TxtCustWoDt.Text == "")
            {
                TxtCustWoDt.Text = SW.DuplicateFilter(CustOrdDate);
            }
            else
            {
                String CustDt;
                CustDt = TxtCustWoDt.Text + Environment.NewLine + CustOrdDate.ToString();
                TxtCustWoDt.Text = SW.DuplicateFilter(CustDt);
                TxtCustWoDt.Text = string.Join(Environment.NewLine, TxtCustWoDt.Lines.Distinct());
            }
        }

        private void GrdExportInvoice1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdExportInvoice1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkStockCheck()
        {
            bool Chk = true;
            if (CmbType.Text == "Manufacturing")
            {
                for (int i = 0; i < GrdExportInvoice.Rows.Count-1; i++)
                {
                    if(Convert.ToString(GrdExportInvoice.Rows[i].Cells[0].Value)=="")
                    {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_finalstock", "ItemCode", Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value), "LocationCode", TxtLocationcode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ExportInvDt", "PartNo", Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value), "ExportInvoiceNo", TxtInvNo.Text ));
                        if (InvoiceQty + Qty < Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                }
                }
            }

            if (CmbType.Text == "Scrap")
            {
                for (int i = 0; i < GrdExportInvoice.Rows.Count-1; i++)
                {
                    double Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ScrapStock", "ItemCode", Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value), "LocationCode", TxtLocationcode.Text));
                    if (StrAction == "Save")
                    {
                        if (Qty < Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                    else
                    {
                        double InvoiceQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ExportInvDt", "PartNo", Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value), "InvoiceNo", TxtInvNo.Text));
                        if (InvoiceQty + Qty < Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value))
                        {
                            MessageBox.Show("This Item " + Convert.ToString(GrdExportInvoice.Rows[i].Cells[7].Value) + " Available Stock Qty is : " + Qty, SW.strCompanyName);
                            Chk = false;
                            return false;
                        }
                    }
                }
            }

            return Chk;
        }

        private void GrdExportInvoice1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int selectedRow = GrdExportInvoice1.Row;
                if (Convert.ToString(GrdExportInvoice1[selectedRow, 1]) != "")
                {
                    if (GrdExportInvoice1.ColSel == 5)
                    {
                        FrmExportInvoice_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        //string sp = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[0].Value));
                        //string[] sps;
                        //sps = sp.Split("/".ToCharArray());
                        //TxtLocationcode.Text = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[6].Value));
                        TxtInvNo.Text = Convert.ToString(GrdExportInvoice1[selectedRow, 1]);
                        //TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                        DisplayJobCard(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                        DisplayPacking(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                        tabAdd.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        CalculateNetTotal();
                        ChkCancel.Visible = true;
                    }
                    else if (GrdExportInvoice1.ColSel == 6)
                    {
                        FrmExportInvoice_Activated("", e);
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            DataTable DeleteDtData = new DataTable();
                            string sp = Convert.ToString(GrdExportInvoice1[selectedRow, 1]);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                           //// TxtLocationcode.Text = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[6].Value));
                            TxtInvNo.Text = sps[0];
                            TxtAccYear.Text = sps[1];
                            DisplayHeaderTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            DisplayDtTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            StrAction = "Delete";
                            ChangeRecord(StrAction);
                            TxtSInvoice.Clear();
                            FillGrid();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void FrmExportInvoice_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsMarketing", "Parent", "Export Invoice", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsMarketing", "Parent", "Export Invoice", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmExportInvoice_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmExportInvoice_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdExportInvoice_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (CmbType.Text == "Manufacturing")
                    {
                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("DC");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 2)
                        {
                            Callsearch("Plan");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 4)
                        {
                            Callsearch("Schedule");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                    }
                    else if (CmbType.Text == "Service")
                    {
                         if (GrdExportInvoice.CurrentCell.ColumnIndex == 7)
                        {
                            Callsearch("Service");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }

                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 12)
                        {
                            Callsearch("UOM");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 7)
                        {
                            Callsearch("Scrap");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExportInvoice_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                
                if (GrdExportInvoice.CurrentCell.ColumnIndex == 0 || GrdExportInvoice.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdExportInvoice.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (comInvType.Text == "Export" || CmbType.Text == "Scrap")
                {
                    Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, UnitRate, CurrencyVal, _packingRate, _PackingAmt, Fri_Rate, friAmt, Insurance_Rate, Insurance_Amount, _Gross, _Pack, _Net, _GrossAmt, _NetAmt, _QtyTot, IGST, CESS, TotalIGST, TotalCess, TotalIGST1, TotalCess1, _TotalINRAmount, _PackAmount;
                    _TotAmt = 0;
                    double TotSubamt = 0;
                    if (TxtCurrencyVal.Text == "")
                    {
                        CurrencyVal = 0.00;
                    }
                    else
                    {
                        CurrencyVal = Convert.ToDouble(TxtCurrencyVal.Text);
                    }
                    for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                    {
                        //_Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                        //_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                        //UnitRate = (_Rate / CurrencyVal);
                        //GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                        //_Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                        //GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                        //_GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                        //_TotAmt = _TotAmt + _GridAmount;

                        _Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                        _Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                        UnitRate = (_Rate * CurrencyVal);
                        _GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                        _TotAmt = _TotAmt + _GridAmount;

                        if (CurrencyVal > 0)
                        {
                            GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                            _Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                            GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[18].Value = (_Rate * _Qty);
                        }



                        _packingRate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[19].Value);
                        _PackingAmt = (_Qty * _packingRate);
                        GrdExportInvoice.Rows[i].Cells[20].Value = _PackingAmt;

                        Fri_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[21].Value);
                        friAmt = (_Qty * Fri_Rate);
                        GrdExportInvoice.Rows[i].Cells[22].Value = friAmt;

                        Insurance_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[23].Value);
                        Insurance_Amount = (_Qty * Insurance_Rate);
                        GrdExportInvoice.Rows[i].Cells[24].Value = Insurance_Amount;

                        TotSubamt = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);

                        //GrdExportInvoice.Rows[i].Cells[25].Value = Insurance_Amount + friAmt + _PackingAmt + _TotINRAmt;
                       /* GrdExportInvoice.Rows[i].Cells[36].Value = Insurance_Amount + friAmt + _PackingAmt + TotSubamt;*/



                    }



                    SubTotal();
                    //TxtTotRs.Text = _TotAmt.ToString();
                    CalculateNetTotal();
                }
                else
                {
                    SubTotal();
                }
                //    if (CmbType.Text == "Scrap")
                //    {            
                //    String PartNo;
                //    Double IssQty, StkQty, OldQty;
                //    StkQty = 0;
                //    IssQty = 0; OldQty = 0;
                //    for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                //    {
                //        SqlConnection con;
                //        con = SW.SwotConnection();
                //        PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                //        IssQty = Convert.ToDouble(GrdExportInvoice.CurrentRow.Cells[13].Value);
                //        string Com = TxtLocationcode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text; ;

                //        DataSet DS1 = new DataSet();
                //        DS1 = BL.InvoiceData("selectScstock", "", "",PartNo,"", 0, 0,"", "","","");
                //        if (DS1.Tables[0].Rows.Count > 0)
                //        {
                //            if (DS1.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                //            {
                //                OldQty = 0;
                //            }
                //            else
                //            {
                //                OldQty = Convert.ToDouble(DS1.Tables[0].Rows[0]["Qty"].ToString());
                //            }
                //        }
                //        if (IssQty > StkQty + OldQty)
                //        {
                //            MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty, SW.strCompanyName);
                //            GrdBatch.Rows[i].Cells[1].Value = "0.0";
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExportInvoice_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                if (GrdExportInvoice.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (comInvType.Text == "Export" || CmbType.Text == "Scrap")
                {
                    Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, UnitRate, CurrencyVal, _packingRate, _PackingAmt, Fri_Rate, friAmt, Insurance_Rate, Insurance_Amount, _Gross, _Pack, _Net, _GrossAmt, _NetAmt, _QtyTot, IGST, CESS, TotalIGST, TotalCess, TotalIGST1, TotalCess1, _TotalINRAmount, _PackAmount;
                    _TotAmt = 0;
                    double TotSubamt = 0;
                    if (TxtCurrencyVal.Text == "")
                    {
                        CurrencyVal = 0.00;
                    }
                    else
                    {
                        CurrencyVal = Convert.ToDouble(TxtCurrencyVal.Text);
                    }
                    for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                    {
                        //_Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                        //_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                        //UnitRate = (_Rate / CurrencyVal);
                        //GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                        //_Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                        //GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                        //_GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                        //_TotAmt = _TotAmt + _GridAmount;

                        _Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                        _Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                        UnitRate = (_Rate * CurrencyVal);
                          _GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                        _TotAmt = _TotAmt + _GridAmount;

                        if(CurrencyVal>0)
                        {
                            GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                            _Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                            GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                        }
                        else
                        {
                            GrdExportInvoice.Rows[i].Cells[18].Value = (_Rate * _Qty);
                        }
                       
                      

                        _packingRate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[19].Value);
                       _PackingAmt = (_Qty * _packingRate);
                       GrdExportInvoice.Rows[i].Cells[20].Value = _PackingAmt;

                        Fri_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[21].Value);
                        friAmt = (_Qty * Fri_Rate);
                        GrdExportInvoice.Rows[i].Cells[22].Value = friAmt;

                        Insurance_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[23].Value);
                       Insurance_Amount = (_Qty * Insurance_Rate);
                       GrdExportInvoice.Rows[i].Cells[24].Value = Insurance_Amount;

                       TotSubamt = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);

                       //GrdExportInvoice.Rows[i].Cells[25].Value = Insurance_Amount + friAmt + _PackingAmt + _TotINRAmt;
                       /*GrdExportInvoice.Rows[i].Cells[36].Value = Insurance_Amount + friAmt + _PackingAmt + TotSubamt;*/



                 
                    }


                    SubTotal();
                    
                    //TxtTotRs.Text = _TotAmt.ToString();
                    CalculateNetTotal();
                }
                else
                {
                    SubTotal();
                }
            //    if (CmbType.Text == "Scrap")
            //    {            
            //    String PartNo;
            //    Double IssQty, StkQty, OldQty;
            //    StkQty = 0;
            //    IssQty = 0; OldQty = 0;
            //    for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
            //    {
            //        SqlConnection con;
            //        con = SW.SwotConnection();
            //        PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
            //        IssQty = Convert.ToDouble(GrdExportInvoice.CurrentRow.Cells[13].Value);
            //        string Com = TxtLocationcode.Text + TxtInvNo.Text + "/" + TxtAccYear.Text; ;

            //        DataSet DS1 = new DataSet();
            //        DS1 = BL.InvoiceData("selectScstock", "", "",PartNo,"", 0, 0,"", "","","");
            //        if (DS1.Tables[0].Rows.Count > 0)
            //        {
            //            if (DS1.Tables[0].Rows[0]["Qty"] == DBNull.Value)
            //            {
            //                OldQty = 0;
            //            }
            //            else
            //            {
            //                OldQty = Convert.ToDouble(DS1.Tables[0].Rows[0]["Qty"].ToString());
            //            }
            //        }
            //        if (IssQty > StkQty + OldQty)
            //        {
            //            MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty, SW.strCompanyName);
            //            GrdBatch.Rows[i].Cells[1].Value = "0.0";
            //        }
            //    }
            //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExportInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdExportInvoice, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdExportInvoice);
                    SW.STRowDelete(GrdBatch);
                    
                }

                if (e.KeyCode == Keys.F1)
                {
                    if (CmbType.Text != "")
                    {
                        if (CmbType.Text == "Manufacturing")
                        {
                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 2)
                            {
                                Callsearch("Plan");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }
                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 0)
                            {
                                Callsearch("Dc");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }
                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 4)
                            {
                                Callsearch("Schedule");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }
                        }
                        else if (CmbType.Text == "Service")
                        {
                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 7)
                            {
                                Callsearch("Service");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }

                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 12)
                            {
                                Callsearch("UOM");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            if (GrdExportInvoice.CurrentCell.ColumnIndex == 7)
                            {
                                Callsearch("Scrap");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Type", SW.strCompanyName);
                    }
                }
              
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdExportInvoice.Rows.Insert(GrdExportInvoice.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdExportInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExportInvoice_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdExportInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExportInvoice_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdExportInvoice);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabAdd_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabAdd.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    GrdExportInvoice.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdExportInvoice.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        CodeGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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

        private void TxtNetTot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtNetTot.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrossTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtGrossTotal.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtTotalQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtFreight.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsurance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtInsurance.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotRs_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotRs_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Digit()
        {
            if (TxtNetTot.Text == "") TxtNetTot.Text = "0.00";
            if (TxtGrossTotal.Text == "") TxtGrossTotal.Text = "0.00";
            if (TxtTotalQty.Text == "") TxtTotalQty.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtInsurance.Text == "") TxtInsurance.Text = "0.00";
            if (TxtTotal.Text == "") TxtTotal.Text = "0.00";
            if (TxtTotRs.Text == "") TxtTotRs.Text = "0.00";
            if (TxtTotal.Text == "") TxtTotal.Text = "0.00";

            if (TxtIgstAmount.Text == "") TxtIgstAmount.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
        }

        private void CalculateNetTotal()
        {
            try
            {
                Digit();

                Double _Gross, _Pack, _Net, _GrossAmt, _PackAmt, _NetAmt, _Tot, _TotAmt, _TotRs, _TotRsAmt,_ins ,_pac, _Freight;
                _GrossAmt = 0; _PackAmt = 0; _NetAmt = 0; _TotAmt = 0; _TotRs = 0; _TotRsAmt = 0;
                double _insAmt = 0, _pacAmt = 0, _FreightAmt = 0;
                
            
                for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                {
                    _Gross = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[36].Value);
                    _Net = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[37].Value);
                    _Tot = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                    _TotRs = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);
                    _Pack = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[42].Value);

                    _ins = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[24].Value);
                    _pac = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[20].Value);
                    _Freight = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[22].Value);

                    _GrossAmt = _GrossAmt + _Gross;
                    _PackAmt = _PackAmt + _pac;
                    _NetAmt = _NetAmt + _Net;
                    _TotAmt = _TotAmt + _Tot;
                    _TotRsAmt = _TotRsAmt + _TotRs;
                    _insAmt = _insAmt + _ins;
                    _pacAmt = _pacAmt + _pac;
                    _FreightAmt = _FreightAmt + _Freight;

                }

                double tax = Convert.ToDouble(TxtIgstAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtCGSTAmount.Text) + Convert.ToDouble(TxtSGSTAmount.Text);


                TxtGrossTotal.Text = _GrossAmt.ToString("0.00");
                txtPackTot.Text = _PackAmt.ToString("0.00");
                TxtNetTot.Text = _NetAmt.ToString("0.00");
                TxtTotal.Text = _TotAmt.ToString("0.00");
                TxtTotRs.Text = _TotRsAmt.ToString("0.00");
                TxtInsurance.Text = _insAmt.ToString("0.00");
                TxtFreight.Text = _FreightAmt.ToString("0.00");

               


                if (TxtTotal.Text != "0.00")
                {
                    SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                    Double NetAmt;
                    NetAmt = (Convert.ToDouble(TxtTotal.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(TxtInsurance.Text));
                    TxtTotal.Text = NetAmt.ToString("0.00");
                    Double Tot = _PackAmt + _insAmt + _FreightAmt + _TotRsAmt + tax;
                    TxtTotal.Text = Tot.ToString();
                    //TxtTotRs.Text = NetAmt.ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

   

        private void TxtFreight_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsurance_Validated(object sender, EventArgs e)
        {
            try
            {
                CalculateNetTotal();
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

                    if (ChkCancel.Checked == true)
                    {
                        if (TxtReason.Text == "")
                        {
                            MessageBox.Show("Enter the Reason");
                            return;
                        }
                    }
                    String S = SW.SWGet_Name("Cancel", "Tbl_ExportInvHd", "ExportInvoiceNo", TxtInvNo.Text);
                    if (S == "1")
                    {
                        MessageBox.Show("This ExportInvoice  Already cancelled");
                        return;
                    }
                }
                if (TxtLocationcode.Text == "")
                {
                    MessageBox.Show("Location Code Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationcode.Focus();
                }
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("Customer Code Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdExportInvoice))
                        {
                            //if (CmbType.Text == "Manufacturing")
                            //{
                            //    if (ChkInnerQty() == false)
                            //    {
                            //        return;
                            //    }
                            //}
                            if (ChkStockCheck() == false)
                            {
                                return;
                            }
                            //for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                            //{

                            //    //if (Convert.ToDateTime(GrdExportInvoice.Rows[i].Cells[20].Value).ToString() == "01/01/0001 00:00:00")
                            //    //{
                            //    //    MessageBox.Show("CT3 Date should not be empty");
                            //    //    return;
                            //    //}
                            //    //if (Convert.ToDateTime(GrdExportInvoice.Rows[i].Cells[21].Value).ToString() == "01/01/0001 00:00:00")
                            //    //{
                            //    //    MessageBox.Show("Validity Date should not be empty");
                            //    //    return;
                            //    //}
                            //    //if (Convert.ToString(GrdExportInvoice.Rows[i].Cells[1].Value) == "")
                            //    //{
                            //    //    MessageBox.Show("DC Date should not be empty");
                            //    //    return;
                            //    //}
                            //}

                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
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

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdBatch.Rows.Clear();
                    GrdPack.Rows.Clear();
                    GrdExportInvoice.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    CodeGen();
                    comInvType.Text = "Export";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
            Double _TotalINR;
            Double _CurrencyVal;
            if (TxtCurrencyVal.Text == "")
            {
                _CurrencyVal = 0.00;
            }
            else
            {
                _CurrencyVal = Convert.ToDouble(TxtCurrencyVal.Text);
            }
            Double _Qty, _Rate, _UnitRate, _Amount, _GridAmount, _TotalINRAmount, _PackAmount, _TotAmt, _GridINRAmt, _TotINRAmt, _TotalAmount, _Gross, _Pack, _Net, _GrossAmt,
                _NetAmt, _QtyTot, IGST, CESS, TotalIGST, TotalCess, TotalIGST1, TotalCess1, _packingRate, _PackingAmt, Fri_Rate, friAmt, Insurance_Rate, Insurance_Amount,
                TotalCGST, TotalSGST, TotalCGST1, TotalSGST1;
            _TotAmt = 0; _TotINRAmt = 0; _TotalAmount = 0; _TotalINRAmount = 0;
            _GrossAmt = 0; _PackAmount = 0; _NetAmt = 0; _QtyTot = 0; IGST = 0; ; CESS = 0; TotalIGST = 0; TotalCess = 0; TotalIGST1 = 0; TotalCess1 = 0; TotalCGST = 0;
            TotalSGST = 0; TotalCGST1 = 0; TotalSGST1 = 0;
            double CurrencyVal = 0, TotSubamt = 0;

            Double _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, TotSBTaxAmt, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
           _SerTaxper, _SBTaxPer, _SerTaxAmt = 0.00, _SBTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _TotTaxAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00;
            _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00; TotSBTaxAmt = 0.00;
            Double OverTaxAmt = 0.00, OverPackAmt = 0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00, _AmorAmt = 0.00, DisAmount = 0.00;
            Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, CGST = 0.00, SGST = 0.00,  UTGST = 0.00;
            for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
            {
                if (comInvType.Text == "Domestic")
                {
                    _Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                    _Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                    _UnitRate = Convert.ToDouble(_Rate / _CurrencyVal);
                    GrdExportInvoice.Rows[i].Cells[16].Value = _UnitRate;
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                    _TotalINR = Math.Round(_UnitRate, 3) * _Qty;
                    GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_TotalINR);
                    _GridINRAmt = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);
                    _TotINRAmt = _TotINRAmt + _GridINRAmt;

                    _packingRate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[19].Value);
                    _PackingAmt = (_Qty * _packingRate);
                    GrdExportInvoice.Rows[i].Cells[20].Value = _PackingAmt;

                    Fri_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[21].Value);
                    friAmt = (_Qty * Fri_Rate);
                    GrdExportInvoice.Rows[i].Cells[22].Value = friAmt;

                    Insurance_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[23].Value);
                    Insurance_Amount = (_Qty * Insurance_Rate);
                    GrdExportInvoice.Rows[i].Cells[24].Value = Insurance_Amount;

                    //GrdExportInvoice.Rows[i].Cells[25].Value = Insurance_Amount + friAmt + _PackingAmt + _TotINRAmt;
                   GrdExportInvoice.Rows[i].Cells[42].Value = Insurance_Amount + friAmt + _PackingAmt + _TotINRAmt;
                }

                _Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                _Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                _TotalAmount = (_Qty * _Rate);
                GrdExportInvoice.Rows[i].Cells[16].Value = _TotalAmount.ToString("0.00");

                if (TxtCurrencyVal.Text == "")
                {
                    CurrencyVal = 0.00;
                }
                else
                {
                    CurrencyVal = Convert.ToDouble(TxtCurrencyVal.Text);
                }

                if (CurrencyVal > 0)
                {
                    _Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                    GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                }
                else
                {
                    GrdExportInvoice.Rows[i].Cells[18].Value = _TotalAmount.ToString("0.00");
                }

                _packingRate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[19].Value);
                _PackingAmt = (_Qty * _packingRate);
                GrdExportInvoice.Rows[i].Cells[20].Value = _PackingAmt;

                Fri_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[21].Value);
                friAmt = (_Qty * Fri_Rate);
                GrdExportInvoice.Rows[i].Cells[22].Value = friAmt;

                Insurance_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[23].Value);
                Insurance_Amount = (_Qty * Insurance_Rate);
                GrdExportInvoice.Rows[i].Cells[24].Value = Insurance_Amount;

                TotSubamt = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[18].Value);

                //GrdExportInvoice.Rows[i].Cells[25].Value = Insurance_Amount + friAmt + _PackingAmt + _TotINRAmt;
                GrdExportInvoice.Rows[i].Cells[42].Value = Insurance_Amount + friAmt + _PackingAmt + TotSubamt;



                _Gross = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[36].Value);
                _Net = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[37].Value);
                _Pack = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[42].Value);
                _GrossAmt = _GrossAmt + _Gross;
                _NetAmt = _NetAmt + _Net;
                _PackAmount = _PackAmount + _Pack;
                _QtyTot = _QtyTot + _Qty;
                _TotalINRAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[42].Value);

                if (Convert.ToString(GrdExportInvoice.Rows[i].Cells[25].Value) != null || Convert.ToString(GrdExportInvoice.Rows[i].Cells[25].Value) != "")
                {
                    _EdPer = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[25].Value);
                    if (_EdPer > 100)
                    {
                        MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
                        GrdExportInvoice.Rows[i].Cells[25].Value = "0.00";
                    }
                    else
                    {
                        if (LState == VState)
                        {
                            GST = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[25].Value) / 2;
                            GST1 = 0.00;
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[25].Value);
                        }

                    }

                }
                else
                {
                    GST = 0.00;
                    GST1 = 0.00;
                }
                GrdExportInvoice.Rows[i].Cells[26].Value = Math.Round(GST, 2);
                GrdExportInvoice.Rows[i].Cells[28].Value = Math.Round(GST, 2);
                GrdExportInvoice.Rows[i].Cells[30].Value = Math.Round(GST1, 2);
                GrdExportInvoice.Rows[i].Cells[27].Value = Math.Round(((_TotalINRAmount) * GST) / 100, 2);
                GrdExportInvoice.Rows[i].Cells[29].Value = Math.Round(((_TotalINRAmount) * GST) / 100, 2);
                GrdExportInvoice.Rows[i].Cells[31].Value = Math.Round(((_TotalINRAmount) * GST1) / 100, 2);
                CGST = CGST + Math.Round(((_TotalINRAmount) * GST) / 100, 2);
                SGST = SGST + Math.Round(((_TotalINRAmount) * GST) / 100, 2);
                IGST = IGST + Math.Round(((_TotalINRAmount) * GST1) / 100, 2);
                UTGST = 0.00;



                //IGST = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[25].Value);
                //TotalIGST = (_TotalINRAmount * IGST) / 100;
                TotalCGST=Convert.ToDouble(CGST);
                TotalSGST = Convert.ToDouble(SGST);
                TotalIGST = Convert.ToDouble(IGST);

                //GrdExportInvoice.Rows[i].Cells[27].Value = Convert.ToDouble(TotalCGST);
                //GrdExportInvoice.Rows[i].Cells[29].Value = Convert.ToDouble(TotalSGST);
                //GrdExportInvoice.Rows[i].Cells[31].Value = Convert.ToDouble(TotalIGST);


                //TotalCGST1 = TotalCGST1 + Convert.ToDouble(TotalCGST);
                //TotalSGST1 = TotalSGST1 + Convert.ToDouble(TotalSGST);
                //TotalIGST1 = TotalIGST1 + Convert.ToDouble(TotalIGST);

                _Tax = CGST + SGST + IGST;

                CESS = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[34].Value);

                TotalCess = (CESS * _Tax) / 100;
                GrdExportInvoice.Rows[i].Cells[35].Value = Convert.ToDouble(TotalCess);
                TotalCess1 = TotalCess1 + Convert.ToDouble(TotalCess);
                GrdExportInvoice.Rows[i].Cells[43].Value = Convert.ToDouble(_TotalINRAmount + _Tax + TotalCess1);
            }
           
                
            TxtTotal.Text = _TotINRAmt.ToString("0.00");
            TxtTotRs.Text = _TotAmt.ToString("0.00");
            TxtGrossTotal.Text=_GrossAmt.ToString("0.00");
            TxtNetTot.Text = _NetAmt.ToString("0.00");
            txtPackTot.Text = _PackAmount.ToString("0.00");
            TxtTotalQty.Text = _QtyTot.ToString("0.00");
            TxtIgstAmount.Text = TotalIGST.ToString("0.00");
            TxtCGSTAmount.Text = TotalCGST.ToString("0.00");
            TxtSGSTAmount.Text = TotalSGST.ToString("0.00");
            TxtCessAmt.Text = TotalCess1.ToString("0.00");
           CalculateNetTotal();
        }

   

    
        private void comInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void GrdExportInvoice_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbType.Text == "Manufacturing")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value)))
                    {
                        if (GrdExportInvoice.CurrentCell.ColumnIndex == 14)
                        {
                            TxtJobPartNo.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                            TxtJobPartName.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[8].Value);
                            TxtJobQty.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[13].Value);
                            TxtPoLineNo.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[44].Value);
                            textBox2.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                            GrpJobCard.Visible = true;
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            groupBox3.Visible = false;
                            GrpPack.Visible = false;
                            LblDelRow.Visible = false;
                            LblInsRow.Visible = false;                          
                            GrpJobCard.Width = 550;
                            GrpJobCard.Height = 320;
                            GrpJobCard.Left = (this.Width / 2) - (GrpJobCard.Width / 2);
                            GrpJobCard.Top = (this.Height / 2) - (GrpJobCard.Height / 2);
                            if (StrAction == "Save")
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value)))
                                {
                                    String DcNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                                    String PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                                    String PoNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                                    String PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                            
                                    if (DtData1.Rows.Count >= 1)
                                    {
                                        if (DtData1.Rows[0]["ExportInvoiceNo"].ToString() != "")
                                        {
                                            FillInnerGrid1(DtData1, "DtData1");
                                        }
                                        else
                                        {
                                            FillInnerGrid2(DtData1, "DtData1");
                                        }
                                    }

                                    TotalJobQty();
                                }
                            }
                            else if (StrAction == "Update")
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid1(DtData1, "DtData1");
                                }
                                TotalJobQty();
                            }
                            MainVisibleStatus("Disable", this);
                        }
                        else if (GrdExportInvoice.CurrentCell.ColumnIndex == 38)
                        {
                            TxtPartNo.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                            TxtPartName.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[8].Value);
                            TxtPoLine.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[44].Value);
                            //if (comInvType.Text == "Domestic")
                            //{
                            //    GrpJobCard.Visible = false;
                            //}
                            //else
                            {
                                TxtPDcNo.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                                TxtPDcDate.Text = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[1].Value);
                                GrpPack.Visible = true;
                                groupBox1.Visible = false;
                                groupBox2.Visible = false;
                                groupBox3.Visible = false;
                                GrpJobCard.Visible = false;
                                GrdExportInvoice.Visible = false;
                                LblDelRow.Visible = false;
                                LblInsRow.Visible = false;
                                GrpPack.Width = 550;
                                GrpPack.Height = 320;
                                GrpPack.Left = (this.Width / 2) - (GrpPack.Width / 2);
                                GrpPack.Top = (this.Height / 2) - (GrpPack.Height / 2);
                            }
                            if (StrAction == "Save")
                            {
                                if (!string.IsNullOrEmpty(GrdExportInvoice.CurrentRow.Cells[7].Value.ToString()))
                                {
                                    String DCNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                                    String PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                                    String PoNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                                    String PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                                    if (DtData2.Rows.Count >= 1)
                                    {
                                        FillInnerGrid(DtData2, "DtData2");
                                    }
                                    //SqlConnection con;
                                    //con = SW.SwotConnection();
                                    //DataSet DS = new DataSet();
                                    //SqlDataAdapter SDA = new SqlDataAdapter("Select * from Tbl_DcPack where DCNo='" + DCNo + "' and PlanNo='" + PlanNo + "' and PONo='" + PoNo + "' and PartCode='" + PartNo + "' order by SINo", con);
                                    //SDA.Fill(DS, "Tbl_DcPack");
                                    //DS = BL.SelectInv1("", PartNo, PoNo, "", "", "", DCNo, PlanNo, "", "SelectDC", "", "", "");
                                    //int row = DS.Tables[0].Rows.Count;
                                    //if (row > 0)
                                    //{
                                    //    GrdPack.Rows.Clear();
                                    //    for (int i = 0; i < row; i++)
                                    //    {
                                    //        GrdPack.Rows.Add();
                                    //        GrdPack.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["NoPack"].ToString();
                                    //        GrdPack.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Pack"].ToString();
                                    //        GrdPack.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                    //    }
                                    //}
                                    //TotalPackQty();
                                }
                            }
                            else if (StrAction == "Update")
                            {
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData2, "DtData2");
                                }
                            }
                            MainVisibleStatus("Disable", this);
                        }
                    }
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                //if (Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value) != string.Empty)
                //{
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdPack.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["ExportInvoiceNo"].ToString() == TxtInvNo.Text) & 
                                (DtData2.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value))
                                &(DtData2.Rows[inti]["WoNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value))
                                & (DtData2.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value)))
                            {
                                GrdPack.Rows.Add();
                                GrdPack.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["BoxNo"].ToString();
                                GrdPack.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["NoPack"].ToString();
                                GrdPack.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Pack"].ToString();
                                GrdPack.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdPack.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["NetWet"].ToString();
                                GrdPack.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["GrossWet"].ToString();
                                intr += 1;
                            }
                        }
                    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TotalPackQty()
        {
            Double _Qty, _Rate, _Amount,_Totpack, _GridAmount, _GridNetWet, _GridGrossWet,_GridPack, _TotAmt, _TotNetWet, _TotGrossWet;
            _TotAmt = 0; _TotNetWet = 0;_TotGrossWet=0;_Totpack=0;
            for (int i = 0; i < GrdPack.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                _Rate = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdPack.Rows[i].Cells[3].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdPack.Rows[i].Cells[3].Value);
                _GridNetWet = Convert.ToDouble(GrdPack.Rows[i].Cells[4].Value);
                _GridGrossWet = Convert.ToDouble(GrdPack.Rows[i].Cells[5].Value);
                _TotAmt = _TotAmt + _GridAmount;
                _TotNetWet = _TotNetWet + _GridNetWet;
                _TotGrossWet = _TotGrossWet + _GridGrossWet;
                _GridPack = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                _Totpack = _Totpack + _GridPack;
                textBox1.Text = _TotAmt.ToString();
                TxtNetWet.Text = _TotNetWet.ToString();
                TxtGrossWet.Text = _TotGrossWet.ToString();
                txtpack.Text = _Totpack.ToString();
            }
        }


        private void FillInnerGrid1(DataTable DataTab, string st)
        {
            try
            {
                if (GrdExportInvoice.CurrentRow.Cells[7].Value != string.Empty)
                {
              
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        if (GrdBatch.CurrentRow != null)
                        {
                            GrdBatch.CurrentRow.Cells[0].Value = "";
                        }
                        GrdBatch.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["ExportInvoiceNo"].ToString() == TxtInvNo.Text) & 
                                (DtData1.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value)) & 
                                (DtData1.Rows[inti]["WoNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value)) &
                                (DtData1.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value)))
                            {
                                GrdBatch.Rows.Add();
                                GrdBatch.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdBatch.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdBatch.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["FIRNo"].ToString();
                                intr += 1;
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

        private void FillInnerGrid2(DataTable DataTab, string st)
        {
            try
            {
                if (GrdExportInvoice.CurrentRow.Cells[7].Value != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        if (GrdBatch.CurrentRow != null)
                        {
                            GrdBatch.CurrentRow.Cells[0].Value = "";
                        }
                        GrdBatch.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if (
                                //(DtData1.Rows[inti]["DCNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value)) & 
                                (DtData1.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value)) &
                                (DtData1.Rows[inti]["WoNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value)) &
                                (DtData1.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value))&
                                  (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(GrdExportInvoice.CurrentRow.Cells[37].Value)))
                            {
                                GrdBatch.Rows.Add();
                                //String com1 = TxtInvNo.Text;
                                GrdBatch.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdBatch.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdBatch.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["FIRNo"].ToString();
                                intr += 1;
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

        private void TotalJobQty()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdBatch.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                GrdBatch.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtJobTotal.Text = _TotAmt.ToString();
            }
        }

        private void MainVisibleStatus(String Status, Form Frm)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = false;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = true;
                }
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
                LblDelRow.Visible = false;
                LblInsRow.Visible = false;
            }
        }

        private void GrdBatch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBatch.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Jobcard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBatch.CurrentCell.ColumnIndex == 0 || GrdBatch.CurrentCell.ColumnIndex == 1)
                {
                    TotalJobQty();
                }
                if (GrdBatch.RowCount > 1)
                {
                    LbljobDelRow.Visible = true;
                }
                else
                {
                    LbljobDelRow.Visible = false;
                }
                if (GrdBatch.CurrentCell.ColumnIndex == 0)
                {
                    LblJobHelp.Visible = true;
                }
                if (GrdBatch.CurrentCell.ColumnIndex == 1)
                {
                    if (GrdBatch.CurrentRow.Cells[0].Value != "")
                    {
                        ChkInnerStockQty();
                    }
                }
                if (Convert.ToString(GrdBatch.CurrentRow.Cells[0].Value) != "")
                {
                    GrdBatch.CurrentRow.Cells[0].ReadOnly = false;
                    GrdBatch.CurrentRow.Cells[1].ReadOnly = false;
                }
                else
                {
                    GrdBatch.CurrentRow.Cells[1].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBatch.CurrentCell.ColumnIndex == 0 || GrdBatch.CurrentCell.ColumnIndex == 1)
                {
                    TotalJobQty();
                }
                if (GrdBatch.RowCount > 1)
                {
                    LbljobDelRow.Visible = true;
                }
                else
                {
                    LbljobDelRow.Visible = false;
                }
                if (GrdBatch.CurrentCell.ColumnIndex == 0)
                {
                    LblJobHelp.Visible = false;
                }
                if (GrdBatch.CurrentCell.ColumnIndex == 1)
                {
                    if (GrdBatch.CurrentRow.Cells[0].Value != "")
                    {
                        ChkInnerStockQty();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBatch, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdBatch.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String PartCode, PoNo, PlanNo, DCNo;
                    DCNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                    PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                    PoNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                    PartCode = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                    SW.STRowDelete(GrdBatch);
                    InnerDataDeleteF2(DtData1, PartCode, PoNo, PlanNo,DCNo);
                }
                SW.SWRowHeaderNo(GrdBatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (GrdBatch.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBatch_Validated(object sender, EventArgs e)
        {
            try
            {
                TotalJobQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkInnerStockQty()
        {
            if (CmbType.Text == "Manufacturing")
            {
                String PartNo;
                Double IssQty, StkQty, OldQty;
                StkQty = 0;
                IssQty = 0; OldQty = 0;
                for (int i = 0; i < GrdBatch.RowCount - 1; i++)
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                    IssQty = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);

                    DataSet DS = new DataSet();
                    DS = BL.InvoiceData("selectjobqty", "", "", PartNo, Convert.ToString(GrdBatch.Rows[i].Cells[0].Value), 0, 0, "", "", "", Convert.ToString(FrmView.ListSubVar2));
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    string Com =  TxtInvNo.Text;

                    DS = new DataSet();
                    DS = BL.InvoiceData("selectInvjobqty", "", "", PartNo, Convert.ToString(GrdBatch.Rows[i].Cells[0].Value), 0, 0, Com, "", "", Convert.ToString(FrmView.ListSubVar2));
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                    if (IssQty > StkQty + OldQty)
                    {
                        MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty, SW.strCompanyName);
                        GrdBatch.Rows[i].Cells[1].Value = "0.0";
                    }
                }
            }
            
        }

        private void InnerDataDeleteF2(DataTable DT1, String PartCode, String PONo, String PlanNo,String DCNo)
        {
            try
            {
                string VntInvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["ExportInvoiceNo"].ToString()) == VntInvNo & (DtData1.Rows[j - 1]["PlanNo"].ToString() == PlanNo) & (DtData1.Rows[j - 1]["WoNo"].ToString() == PONo) & (DtData1.Rows[j - 1]["PartNo"].ToString() == PartCode))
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

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            try
            {
             //   ChkInnerStockQty();
                for (int i = 0; i < GrdBatch.RowCount; i++)
                {
                    if (Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) == null)
                    {
                        if (Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value) > 0.00)
                        {
                            MessageBox.Show("JobCard Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalJobQty();

                double qty = Convert.ToDouble(GrdExportInvoice.CurrentRow.Cells[13].Value);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdBatch.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("JobCard No should not be empty", SW.strCompanyName);
                        GrdBatch.Rows[i].Cells[1].Value = 0.00;
                        GrdBatch.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }

                if (qty == a)
                {
                    string com =TxtInvNo.Text;
                    InnerDataDel1(DtData1);
                    for (int i = 0; i < GrdBatch.RowCount -1; i++)
                    {
                       
                        //DtData2.Rows.Clear();
                        DRow1 = DtData1.NewRow();
                        DRow1["ExportInvoiceNo"] = Convert.ToString(com);
                        DRow1["DCNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                        DRow1["PoLineNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[37].Value);
                        DRow1["PlanNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                        DRow1["WoNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                        DRow1["PartNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                        DRow1["JobCardNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[0].Value);
                        DRow1["Qty"] = Convert.ToString(GrdBatch.Rows[i].Cells[1].Value);
                        DRow1["FIRNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[2].Value);
                        DRow1["SINO"] = Convert.ToInt32(i + 1);
                        DRow1["Rowno"] = Convert.ToInt32(GrdExportInvoice.CurrentCell.RowIndex + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }

                    GrpJobCard.Visible = false;
                    GrdExportInvoice.Visible = true;
                    MainVisibleStatus("Enable", this);
                    LblDelRow.Visible = true;
                    LblInsRow.Visible = true;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    LblHelp1.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    GrpPack.Visible = false;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with JobCard Quantity::" + qty, SW.strCompanyName);
                }
                Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GrdExportInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                GrpPack.Visible = false;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel1(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtInvNo.Text );
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string DCNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                        string PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                        string PONo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                        string PartCode = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                        string PoLineNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[37].Value);
                        if ((DtData1.Rows[j - 1]["ExportInvoiceNo"].ToString() == InvNo & DtData1.Rows[j - 1]["PlanNo"].ToString() == PlanNo 
                            & DtData1.Rows[j - 1]["WoNo"].ToString() == PONo
                            & DtData1.Rows[j - 1]["PartNo"].ToString() == PartCode & DtData1.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo))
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

        public void DisplayJobCard(String InvoiceNo)
        {
            try
            {
                String Type = "SelectJobCard";
                String com1 =  TxtInvNo.Text; 
                DtData1 = BL.ExportInvdelete(com1, Type,"","");
                GrdBatch.Rows[0].Cells[1].Selected = true;
                FillInnerGrid1(DtData1, "DtData1");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        public void DisplayPacking(String InvoiceNo)
        {
            try
            {
                String Type = "SelectPacking";
                String com1 = TxtInvNo.Text;
                DtData2 = BL.ExportInvdelete(com1, Type, "", "");
                FillInnerGrid(DtData2, "DtData2");
                TotalPackQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void QuantityCal()
        {
            Double _AmountJob, _GridAmountJob, _TotAmtJob;
            _TotAmtJob = 0;
            for (int i = 0; i < GrdBatch.RowCount - 1; i++)
            {
                _AmountJob = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                GrdBatch.Rows[i].Cells[1].Value = Convert.ToDouble(_AmountJob);
                _GridAmountJob = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                _TotAmtJob = _TotAmtJob + _GridAmountJob;
                TxtJobTotal.Text = _TotAmtJob.ToString();
            }
        }

        private void TxtSInvoice_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSInvoice.Text != "")
                {
                    /*GrdExportInvoice1.Rows.Clear();
                       DataSet DS = new DataSet();
                       DS = BL.ExportInvselect(FrmView.listvar, "SelectHd","","");
                       int row = DS.Tables[0].Rows.Count;
                       if (row > 0)
                       {
                           for (int i = 0; i < row; i++)
                           {
                               GrdExportInvoice1.Rows.Add();
                               GrdExportInvoice1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ExportInvoiceNo"].ToString();
                               GrdExportInvoice1.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
                               GrdExportInvoice1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                               GrdExportInvoice1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                               GrdExportInvoice1.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                           }
                       }*/
                    
                    DataSet DS = new DataSet();
                    DS.Tables.Clear();
                    DS = BL.ExportInvselect(FrmView.listvar, "SelectHd", "", "", "", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdExportInvoice1.DataSource = DS.Tables[0];

                        SW.SWRowHeaderNocomp(GrdExportInvoice1);

                    }
                    else
                    {
                        GrdExportInvoice1.DataSource = DS.Tables[0];
                        GrdExportInvoice1.Refresh();

                    }


                }
            }



            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Invoice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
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

        private void TxtSInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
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

        private void TxtSInvoice_Enter(object sender, EventArgs e)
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

        private void TxtSInvoice_Leave(object sender, EventArgs e)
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

        private void ChkDelivery_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkDelivery.Checked == true)
            {
                TxtDelivery.Visible = true;
            }
            else
            {
                TxtDelivery.Visible = false;
            }
        }

        private void TxtLocationcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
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

        private void TxtLocationcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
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

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Deliveryat");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("Deliveryat");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
            //        FrmV.ShowDialog(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Deliveryat");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdExportInvoice1_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSInvoice.Clear();
            //FillGrid();

            DataSet DS = new DataSet();
            DS.Tables.Clear();
            DS = BL.ExportInvselect("", "Fill1", TxtFrom.Text, TxtTo.Text, "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];

                SW.SWRowHeaderNocomp(GrdExportInvoice1);

                /*  for (int i = 0; i < row; i++)
                  {
                      GrdExportInvoice1.Rows.Add();
                      GrdExportInvoice1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ExportInvoiceNo"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
                      GrdExportInvoice1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                      GrdExportInvoice1.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                  } */
            }
            else
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];
                GrdExportInvoice1.Refresh();
            }

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }
        private void FillGrid1()
        {
            //GrdExportInvoice1.Rows.Clear();
            //DataSet DS = new DataSet();
            //DS = BL.ExportInvselect(TxtSInvoice.Text, "Fill1", "", "");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdExportInvoice1.Rows.Add();
            //        GrdExportInvoice1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ExportInvoiceNo"].ToString();
            //        GrdExportInvoice1.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ExportInvoiceDt"]).ToString("dd/MM/yyyy");
            //        GrdExportInvoice1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
            //        GrdExportInvoice1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
            //        GrdExportInvoice1.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
            //    }
            //}



            DataSet DS = new DataSet();
            DS.Tables.Clear();
            DS = BL.ExportInvselect(TxtSInvoice.Text, "FillProcess", TxtFrom.Text, TxtTo.Text, "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];
                SW.SWRowHeaderNocomp(GrdExportInvoice1);
            }
            else
            {
                GrdExportInvoice1.DataSource = DS.Tables[0];
                GrdExportInvoice1.Refresh();
            }


        }

        private void GrdPack_Validated(object sender, EventArgs e)
        {
            try
            {
                TotalPackQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                int crosssum = 0;
                int netsum = 0;
                for (int i = 0; i < GrdPack.RowCount; i++)
                {
                    if (Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value) == 0.00)
                        {
                            MessageBox.Show("Packing / Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalPackQty();
                double qty = Convert.ToDouble(GrdExportInvoice.CurrentRow.Cells[13].Value);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdPack.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdPack.Rows[i].Cells[1].Value) == "" || Convert.ToString(GrdPack.Rows[i].Cells[1].Value) == null)
                    {
                        MessageBox.Show("JobCard No should not be empty", SW.strCompanyName);
                        GrdPack.Rows[i].Cells[2].Value = 0.00;
                        GrdPack.Rows.Clear();
                        return;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdPack.Rows[i].Cells[3].Value);
                        a = a + count;
                    }
                }

                if (qty == a)
                {
                    InnerDataDel(DtData2);
                    for (int i = 0; i < GrdPack.RowCount - 1; i++)
                    {
                        string com = TxtInvNo.Text ;
                        DRow1 = DtData2.NewRow();
                        //DtData1.Rows.Clear();
                        DRow1["ExportInvoiceNo"] = Convert.ToString(com);
                        DRow1["DCNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                        DRow1["PoLineNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[44].Value);
                        DRow1["PlanNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                        DRow1["WoNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                        DRow1["PartNo"] = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);                      
                        DRow1["BoxNo"] = Convert.ToInt32(i + 1);
                        DRow1["NoPack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                        DRow1["Pack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                        DRow1["Qty"] = Convert.ToDouble(GrdPack.Rows[i].Cells[3].Value);
                        DRow1["NetWet"] = Convert.ToDouble(GrdPack.Rows[i].Cells[4].Value);
                        DRow1["GrossWet"] = Convert.ToDouble(GrdPack.Rows[i].Cells[5].Value);
                        DRow1["SINO"] = Convert.ToInt32(i + 1);
                        DRow1["RowNo"] = Convert.ToInt32(GrdExportInvoice.CurrentCell.RowIndex + 1);

                        crosssum += Convert.ToInt32(GrdPack.Rows[i].Cells[5].Value);
                        netsum += Convert.ToInt32(GrdPack.Rows[i].Cells[4].Value);

                        GrdExportInvoice.CurrentRow.Cells[23].Value = TxtGrossWet.Text;
                        GrdExportInvoice.CurrentRow.Cells[24].Value = TxtNetWet.Text;
                        GrdExportInvoice.CurrentRow.Cells[29].Value = txtpack.Text;
                        DtData2.Rows.Add(DRow1);
                       
                        DtAllocate1 = DtData1;
                        TxtTotal.Visible = true;
                    }
                    GrdExportInvoice.CurrentRow.Cells[36].Value = crosssum;
                    GrdExportInvoice.CurrentRow.Cells[37].Value = netsum;

                    GrpPack.Visible = false;
                    GrdExportInvoice.Visible = true;
                    MainVisibleStatus("Enable", this);
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    LblHelp1.Visible = false;
                    LblDelRow.Visible = false;
                    LblInsRow.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;

                }
                else
                {
                    MessageBox.Show("Total Packing mismatch with  Quantity::" + qty, SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpPack.Visible = false;
                GrdExportInvoice.Visible = true;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblHelp1.Visible = false;
                TxtCustCode.Enabled = true;
                groupBox3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString( TxtInvNo.Text );
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String DCNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                        String PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                        String PoNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                        String PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                        String PoLineNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[44].Value);


                        if ((DtData2.Rows[j - 1]["ExportInvoiceNo"].ToString() == InvNo & DtData2.Rows[j - 1]["PlanNo"].ToString() == PlanNo
                            & DtData2.Rows[j - 1]["WoNo"].ToString() == PoNo & DtData2.Rows[j - 1]["PartNo"].ToString() == PartNo &
                            DtData2.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void GrdPack_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2 || GrdPack.CurrentCell.ColumnIndex == 3)
                {
                    TotalPackQty();
                }
                if (GrdPack.RowCount > 1)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
                if (Convert.ToString(GrdPack.CurrentRow.Cells[1].Value) != "")
                {
                    GrdPack.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[2].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[3].ReadOnly = false;
                }
                else
                {
                    GrdPack.CurrentRow.Cells[2].ReadOnly = true;
                    GrdPack.CurrentRow.Cells[3].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2 || GrdPack.CurrentCell.ColumnIndex == 3)
                {
                    TotalPackQty();
                }
                if (GrdPack.RowCount > 2)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {
                    String PartNo, PoNo, DCNo, PlanNo;
                    DCNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[0].Value);
                    PlanNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[2].Value);
                    PoNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[5].Value);
                    PartNo = Convert.ToString(GrdExportInvoice.CurrentRow.Cells[7].Value);
                    SW.STRowDelete(GrdPack);
                    InnerDataDelF2(DtData1, DCNo, PartNo, PoNo, PlanNo);
                }
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF2(DataTable DT1, String DCNo, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntInvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString()) == VntInvNo & (DtData1.Rows[j - 1][9].ToString()) == PlanNo  & (DtData1.Rows[j - 1][2].ToString()) == PONo &  (DtData1.Rows[j - 1][3].ToString()) == PartCode)
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void GrdExportInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "Scrap")
                {
                    if (GrdExportInvoice.CurrentCell.ColumnIndex == 7)
                    {
                        Callsearch("Scrap");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    }
                }
            }
            else
            {
                MessageBox.Show("Select Type", SW.strCompanyName);
            }
        }

        private void TxtCurrencyVal_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtCurrencyVal_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtCurrencyVal_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
           // CallAccountDetails();
        }

        private void GrdAccount_DoubleClick(object sender, EventArgs e)
        {
            if (GrdAccount.ColSel == 2)
            {                    
                Callsearch("AccountCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                FrmV.Show(this);
            }
            
        }

        private void GrdAccount_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
           
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdAccount.ColSel == 2)
                    {
                       
                        Callsearch("AccountCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    }
                }
            
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdAccount, GrdAccount.Cols.Count, 13);
            }
        }

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                if (GrdAccount.ColSel == 2)
                {

                    Callsearch("AccountCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                    FrmV.Show(this);
                }
            }
            
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TxtLocationcode.Text == "")
            {
                MessageBox.Show("LocationCode Should not be empty");
                return;
            }
            else if (CmbType.Text == "Manufacturing")
            {
                // DtData.Rows.Clear();
                //DtData1.Rows.Clear();
                //DtData2.Rows.Clear();
                GrdBatch.Rows.Clear();
                GrdPack.Rows.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                GrdExportInvoice.Rows.Clear();
                GrdAccount.Rows.Count = 1;
                GrdAccount.Rows.Count = 2;
                GrdExportInvoice.Rows.Clear();
               // SW.SWCntrlsClear(this);
                comInvType.Text="Export";
                CodeGen();
                GrdExportInvoice.Columns[7].ReadOnly = true;
                GrdExportInvoice.Columns[8].ReadOnly = true;
                DTP3.Visible = false;
            }
            else if (CmbType.Text == "Service")
            {
                GrdExportInvoice.Columns[7].ReadOnly = false;
                GrdExportInvoice.Columns[8].ReadOnly = false;
                TxtCustWo.Enabled = true;
                DTP3.Visible = true;
                CodeGen();
            }
           
            else
            {
                //DtData1.Rows.Clear();
                //DtData2.Rows.Clear();
                GrdBatch.Rows.Clear();
                GrdPack.Rows.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                GrdExportInvoice.Rows.Clear();
                GrdAccount.Rows.Count = 1;
                GrdAccount.Rows.Count = 2;
                GrdExportInvoice.Rows.Clear();
             //   SW.SWCntrlsClear(this);
                comInvType.Text = "Export";
                CodeGen();
                GrdExportInvoice.Columns[7].ReadOnly = true;
                GrdExportInvoice.Columns[8].ReadOnly = true;
                DTP3.Visible = false;
            }
        }

        private void TxtCurrencyVal_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdExportInvoice_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
           SubTotal();
        }

        private void GrdExportInvoice_Validated(object sender, EventArgs e)
        {
            if (comInvType.Text == "Export" || CmbType.Text == "Scrap")
            {
                Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt, UnitRate, CurrencyVal;
                _TotAmt = 0;
                if (TxtCurrencyVal.Text == "")
                {
                    CurrencyVal = 0.00;
                }
                else
                {
                    CurrencyVal = Convert.ToDouble(TxtCurrencyVal.Text);
                }
                for (int i = 0; i < GrdExportInvoice.RowCount - 1; i++)
                {
                    //_Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                    //_Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                    //UnitRate = (_Rate / CurrencyVal);
                    //GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                    //_Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                    //GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                    //_GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                    //_TotAmt = _TotAmt + _GridAmount;
                    _Qty = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[13].Value);
                    _Rate = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[15].Value);
                    UnitRate = (_Rate * CurrencyVal);
                    GrdExportInvoice.Rows[i].Cells[17].Value = Convert.ToDouble(UnitRate);
                    _Amount = Convert.ToDouble(_Qty * Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[17].Value));
                    GrdExportInvoice.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdExportInvoice.Rows[i].Cells[16].Value);
                    _TotAmt = _TotAmt + _GridAmount;
                }
                TxtTotal.Text = _TotAmt.ToString("0.00");
                //TxtTotRs.Text = _TotAmt.ToString();
                SubTotal();
                CalculateNetTotal();
            }
            else
            {
                SubTotal();
            }
        }

        private void label27_Click(object sender, EventArgs e)
        {

        }

        private void TxtCurrencyVal_Validated(object sender, EventArgs e)
        {
            SW.NumberFormatfour(TxtCurrencyVal);
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCancel.Checked == true)
            {
                BtnSubmit.Enabled = true;
                LblReason.Visible = true;
                TxtReason.Visible = true;
                CanDPT.Visible = true;
            }
            else
            {
                LblReason.Visible = false;
                TxtReason.Visible = false;
                CanDPT.Visible = false;
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdExportInvoice1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdExportInvoice1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdExportInvoice1.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();

        }

        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.ExportInvselect(TxtSInvoice.Text, "Fill1", "", "", "", "");
            int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void GrdExportInvoice1_Click(object sender, EventArgs e)
        {
            try
            {
                if (GrdExportInvoice1.MouseRow > 0)
                {
                    int selectedRow = GrdExportInvoice1.Row;
                    if (Convert.ToString(GrdExportInvoice1[selectedRow, 1]) != "")
                    {
                        if (GrdExportInvoice1.ColSel == 5)
                        {
                            FrmExportInvoice_Activated("", e);
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            //string sp = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[0].Value));
                            //string[] sps;
                            //sps = sp.Split("/".ToCharArray());
                            //TxtLocationcode.Text = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[6].Value));
                            TxtInvNo.Text = Convert.ToString(GrdExportInvoice1[selectedRow, 1]);
                            //TxtAccYear.Text = sps[1];
                            DisplayHeaderTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            DisplayDtTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            DisplayJobCard(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            DisplayPacking(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            DisplayDtFOBTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                            tabAdd.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            CalculateNetTotal();
                            ChkCancel.Visible = true;
                        }
                        else if (GrdExportInvoice1.ColSel == 6)
                        {
                            FrmExportInvoice_Activated("", e);
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                DataTable DeleteDtData = new DataTable();
                                string sp = Convert.ToString(GrdExportInvoice1[selectedRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                //// TxtLocationcode.Text = (Convert.ToString(GrdExportInvoice1.CurrentRow.Cells[6].Value));
                                TxtInvNo.Text = sps[0];
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(GrdExportInvoice1[selectedRow, 1]));
                                StrAction = "Delete";
                                ChangeRecord(StrAction);
                                TxtSInvoice.Clear();
                                FillGrid();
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {

            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void TxtGrossTotal_Click(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void TxtNetTot_Click(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtInvDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void GrdFOB_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdFOB.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdFOB, GrdFOB.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdFOB);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdFOB);
            }
        }

        private void TxtInvDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtInvDt);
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

        private void TxtInvDt_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Service")
            {
                TxtCustWoDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtCurrencyName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCurrencyName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (CmbType.Text == "Manufacturing")
                    {
                        Callsearch("Currency");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrencyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbType.Text == "Manufacturing")
                        {
                            Callsearch("Currency");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrencyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (CmbType.Text == "Manufacturing")
                        {
                            Callsearch("Currency");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ExportInvoice");
                            FrmV.Show(this);
                        }
                    }
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
