using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;
using System.IO;
using Microsoft.Office.Interop.Excel;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmProductCost : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmProductCost()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ProductNo":
                       /// SW.SWComSearch("select distinct ProductNo,ProductName,a.CustomerCode,b.CustomerName from Tbl_ProductDetailsHd as a,Tbl_CustomerHt as b where a.CustomerCode=b.CustomerCode", "ProductNo", "a.ProductNo", "a.ProductName", this, "where", "Product No", "Product Name", "Desc", "a.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("select distinct a.ProductNo,a.ProductName,b.CustomerGroupCode,b.CustomerGroupName from Tbl_ProductDetailsHd as a,Tbl_CustomerGroupMaster as b where a.CustomerCode=b.CustomerGroupCode  ", "ProductNo", "a.ProductNo", "a.ProductName", this, "where", "Product No", "Product Name", "Desc", "b.CustomerGroupCode", "Customer Code", "b.CustomerGroupName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ProductNo":
                        txtProductNo.Text = FrmView.listvar;
                        txtProductName.Text = FrmView.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {

            //    DataSet ds = new DataSet();


            //    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
              
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
            //    GrdPOFlx.Tree.Column = 0;
            //    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
            //    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
            //    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
              

            //    GrdPOFlx.Rows.Count = 5;
            //    GrdPOFlx.Rows.Fixed = 5;
            //    GrdPOFlx.Cols.Count = 18;
            //    // allow merging (that's the whole point)

               

            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[0, i] = "Metal Forms Private Limited" ;
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[1, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[2, i] = "COST DATA";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[3, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[4, i] = "ACTUAL";

            //    GrdPOFlx.Rows[0].AllowMerging = true;
            //    GrdPOFlx.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[1].AllowMerging = true;
            //    GrdPOFlx.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[2].AllowMerging = true;
            //    GrdPOFlx.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[3].AllowMerging = true;
            //    GrdPOFlx.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[4].AllowMerging = true;
            //    GrdPOFlx.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //    GrdPOFlx.ExtendLastCol = true;
            //    //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.Simple;
            //    GrdPOFlx.Tree.Column = 0;

            //    DataTable DtHeaderq = new DataTable();
            //    DtHeaderq = BL.BOMReport("Header", txtProductNo.Text, "");

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[5, 0] = "Product No :";
            //    GrdPOFlx[5, 1] = DtHeaderq.Rows[0]["ProductNo"].ToString();
            //    GrdPOFlx[5, 4] = "Revision No :";
            //    GrdPOFlx[5, 5] = DtHeaderq.Rows[0]["BOMNo"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[6, 0] = "PRODUCT NAME: ";
            //    GrdPOFlx[6, 1] = DtHeaderq.Rows[0]["ProductName"].ToString();
            //    GrdPOFlx[6, 4] = "Revision Date :";
            //    GrdPOFlx[6, 5] = DtHeaderq.Rows[0]["BOMDate"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[7, 0] = "CUSTOMER NAME: ";
            //    GrdPOFlx[7, 1] = DtHeaderq.Rows[0]["CustName"].ToString();
            //    GrdPOFlx[7, 4] = "Page No :";
            //    GrdPOFlx[7, 5] = "";// DtHeaderq.Rows[0]["BOMDate"].ToString();

            //    GrdPOFlx.Rows.Add();

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[9, 0] = "MATERIAL COST :";

            //    GrdPOFlx.Rows.Add();
                


            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[11, 0] = "Raw Material :";
              
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

        
            }

                
        }

        private void FrmMRPReport_Load(object sender, EventArgs e)
        {
            try
            {
                
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMRPReport_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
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

      

        private void txtProductNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
            FrmV.Show(this);
        }

        private void txtProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                SW.SWFormKeyPress(this, 13);
            }
            else
            {

                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
                FrmV.Show(this);

            }
            {
                e.Handled = true;
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            if (txtProductNo.Text != "")
            {
                //////////////////////////////////////////////////////
                double Recoveryq = 0;
                double ICCq = 0;
                double TotalICCq = 0;
                double PWCSq = 0;
                double RMPRq = 0;
                string toolmaintiainpercentage;
                string Srejectionpercentage;
                System.Data.DataTable Dtbankq = new System.Data.DataTable();
                System.Data.DataTable DtHeaderq = new System.Data.DataTable();
                System.Data.DataTable DtSUMq = new System.Data.DataTable();
                System.Data.DataTable DtOffCutq = new System.Data.DataTable();
                System.Data.DataTable DtFinishedq = new System.Data.DataTable();
                System.Data.DataTable DtMRPStdq = new System.Data.DataTable();
                System.Data.DataTable DtICCq = new System.Data.DataTable();
                System.Data.DataTable DtPWCSq = new System.Data.DataTable();
                System.Data.DataTable DtReportq = new System.Data.DataTable();

                DtReportq = BL.BOMReport("ank", txtProductNo.Text, "");
                DtHeaderq = BL.BOMReport("Header", txtProductNo.Text, "");
                DtSUMq = BL.BOMReport("Tax", "", "");
                DtOffCutq = BL.BOMReport("Offcut", txtProductNo.Text, "");
                DtFinishedq = BL.BOMReport("Finished", txtProductNo.Text, "");
                DtMRPStdq = BL.BOMReport("MRPStd", txtProductNo.Text, "");
                DtICCq = BL.BOMReport("ICC", txtProductNo.Text, "");
                DtPWCSq = BL.BOMReport("PWCS", txtProductNo.Text, "");
                if (DtHeaderq.Rows.Count > 0)
                {
                    string pnoq = DtHeaderq.Rows[0]["ProductNo"].ToString();
                    string BOMRevNoq = DtHeaderq.Rows[0]["BOMNo"].ToString();
                    string ProductNameq = DtHeaderq.Rows[0]["ProductName"].ToString();
                    string BOMRevDateq = DtHeaderq.Rows[0]["BOMDate"].ToString();
                    string CustNameq = DtHeaderq.Rows[0]["CustName"].ToString();
                    string FinishedWgtq = DtFinishedq.Rows[0]["FinishedWgt"].ToString();
                    string MRPSTDq = DtMRPStdq.Rows[0]["MRPSTD"].ToString();
                    string MRPSTDICCq = DtICCq.Rows[0]["MRPSTDICC"].ToString();
                    string MRPSTDPWCSq = DtPWCSq.Rows[0]["MRPSTDPWCS"].ToString();
                    double Iccq = 0;

                    Iccq = Convert.ToDouble(MRPSTDICCq) * 2;
                    if (DtReportq.Rows.Count > 0)
                    {

                        for (int k = 0; k < DtReportq.Rows.Count; k++)
                        {
                            double countq = 0;
                            double s1q = 0;
                            double s2q = 0;
                            double totq = 0;
                            double Rawtotq = 0;
                            double inputq = 0;
                            double finishedq = 0;
                            double Costq = 0;

                            Dtbankq = BL.BOMReport("Report", txtProductNo.Text, DtReportq.Rows[k]["MaterialCategory"].ToString());
                            string wcc = DtReportq.Rows[k]["MaterialCategory"].ToString();
                            if (Dtbankq.Rows.Count > 0)
                            {
                                for (int i = 0; i < Dtbankq.Rows.Count; i++)
                                {

                                    string PartNoq = Dtbankq.Rows[i]["PartNo"].ToString();
                                    string PartNameq = Dtbankq.Rows[i]["PartName"].ToString();
                                    string MaterialCategoryq = Dtbankq.Rows[i]["MaterialCategory"].ToString();
                                    string Standardq = Dtbankq.Rows[i]["Standard"].ToString();
                                    string Gradeq = Dtbankq.Rows[i]["Grade"].ToString();
                                    string Lengthq = Dtbankq.Rows[i]["Length"].ToString();
                                    string Widthq = Dtbankq.Rows[i]["Width"].ToString();
                                    string dtQtyq = Dtbankq.Rows[i]["dtQty"].ToString();
                                    string UOMq = Dtbankq.Rows[i]["UOM"].ToString();
                                    string NCPBq = Dtbankq.Rows[i]["NCPB"].ToString();
                                    string FinishedWeightq = Dtbankq.Rows[i]["FinishedWeight"].ToString();
                                    string Thicknessq = Dtbankq.Rows[i]["Thickness"].ToString();
                                    string Sectionq = Dtbankq.Rows[i]["SectionWeight"].ToString();
                                    string Blankq = Dtbankq.Rows[i]["Blank"].ToString();
                                    string BeforeTaxq = Dtbankq.Rows[i]["Rate"].ToString();//DtSUMq.Rows[0]["ForDestBeforeTax"].ToString();
                                    string Offcutwasteq = Dtbankq.Rows[i]["Offcutwaste"].ToString();
                                    s1q = (Convert.ToDouble(Blankq) * Convert.ToDouble(Offcutwasteq) / 100);
                                    s2q = s1q + (Convert.ToDouble(Blankq));

                                    totq = (Convert.ToDouble(s2q)) * (Convert.ToDouble(BeforeTaxq));

                                    countq = countq + Convert.ToDouble(Blankq);
                                    Rawtotq = Rawtotq + Convert.ToDouble(totq);
                                    inputq = inputq + Convert.ToDouble(s2q);

                                }


                                finishedq = Convert.ToDouble(inputq) - Convert.ToDouble(FinishedWgtq);

                                PWCSq = Convert.ToDouble(Rawtotq) * Convert.ToDouble(MRPSTDPWCSq) / 100;
                                RMPRq = Convert.ToDouble(PWCSq) + Convert.ToDouble(Rawtotq);
                                Costq = Convert.ToDouble(finishedq) * Convert.ToDouble(MRPSTDq);
                                Recoveryq = Convert.ToDouble(Rawtotq) - Convert.ToDouble(Costq);
                                ICCq = Convert.ToDouble(Recoveryq) * Iccq / 100;
                                TotalICCq = Convert.ToDouble(Recoveryq) + Convert.ToDouble(ICCq);
                                //Session["TotalICCq"] = Convert.ToString(TotalICCq);

                            }
                        }
                    }
                }

                //////////////////////////////////////////////////////

                double totalf = 0;

                System.Data.DataTable Dtbankfun = new System.Data.DataTable();
                System.Data.DataTable DtSUMfun = new System.Data.DataTable();
                System.Data.DataTable atankfun = new System.Data.DataTable();
                System.Data.DataTable DtReportfun = new System.Data.DataTable();
                System.Data.DataTable Dtank = new System.Data.DataTable();
                System.Data.DataTable Dtank1 = new System.Data.DataTable();
                System.Data.DataTable Dtank2 = new System.Data.DataTable();
                Dtank = BL.ManHourReport("PHOSPATE", txtProductNo.Text, "");
                Dtank1 = BL.ManHourReport("PAINT", txtProductNo.Text, "");
                Dtank2 = BL.ManHourReport("BAKING", txtProductNo.Text, "");

                DtReportfun = BL.ManHourReport("ank", txtProductNo.Text, "");
                string phoscost = "";
                if (Dtank.Rows.Count > 0)
                {
                    phoscost = Dtank.Rows[0]["Cost"].ToString();
                }
                else
                {
                    phoscost = "0";
                }
                string paintcost = "";
                if (Dtank1.Rows.Count > 0)
                {
                    paintcost = Dtank1.Rows[0]["cost"].ToString();
                }
                else
                {
                    paintcost = "0";
                }
                double bakingcost = 0;
                string Bakingcost = "";
                if (Dtank2.Rows.Count > 0)
                {
                    for (int ak = 0; ak < Dtank2.Rows.Count; ak++)
                    {
                        Bakingcost = Dtank2.Rows[ak]["Cost"].ToString();
                        bakingcost = bakingcost + Convert.ToDouble(Bakingcost);
                    }
                }
                else
                {
                    Bakingcost = "0";
                }

                Dtbankfun = BL.ManHourReport("Report", txtProductNo.Text, "");

                if (Dtbankfun.Rows.Count > 0)
                {
                    for (int kf = 0; kf < DtReportfun.Rows.Count; kf++)
                    {
                        double PO1f = 0;
                        double TE1f = 0;
                        double WL1f = 0;
                        double PA1f = 0;
                        double HL1f = 0;
                        double POT1f = 0;
                        double TET1f = 0;
                        double WLT1f = 0;
                        double PAT1f = 0;
                        double HLT1f = 0;
                        double manhourf = 0;
                        double TOT1f = 0;

                        string wcc = DtReportfun.Rows[kf]["WorkCenterName"].ToString();
                        Dtbankfun = BL.ManHourReport("Load", txtProductNo.Text, wcc);
                        if (Dtbankfun.Rows.Count > 0)
                        {
                            for (int ig = 0; ig < Dtbankfun.Rows.Count; ig++)
                            {

                                string PartNof = Dtbankfun.Rows[ig]["PartNo"].ToString();
                                string BatchQtyf = Dtbankfun.Rows[ig]["BatchQty"].ToString();
                                string OperationNamef = Dtbankfun.Rows[ig]["OperationName"].ToString();
                                string machinenosf = Dtbankfun.Rows[ig]["machinenos"].ToString();
                                string ToolSettingf = Dtbankfun.Rows[ig]["ToolSetting"].ToString();
                                string ToolRemovingf = Dtbankfun.Rows[ig]["ToolRemoving"].ToString();
                                string POPf = Dtbankfun.Rows[ig]["POP"].ToString();
                                string TEPf = Dtbankfun.Rows[ig]["TEP"].ToString();
                                string WLPf = Dtbankfun.Rows[ig]["WLP"].ToString();
                                string PAPf = Dtbankfun.Rows[ig]["PAP"].ToString();
                                string HLPf = Dtbankfun.Rows[ig]["HLP"].ToString();
                                string TotalManPowerf = Dtbankfun.Rows[ig]["TotalManPower"].ToString();
                                string POf = Dtbankfun.Rows[ig]["PO"].ToString();
                                string TEf = Dtbankfun.Rows[ig]["TE"].ToString();
                                string WLf = Dtbankfun.Rows[ig]["WL"].ToString();
                                string PAf = Dtbankfun.Rows[ig]["PA"].ToString();
                                string HLf = Dtbankfun.Rows[ig]["HL"].ToString();
                                string TotalManHoursf = Dtbankfun.Rows[ig]["TotalManHours"].ToString();
                                double POTf;
                                double TETf;
                                double WLTf;
                                double PATf;
                                double HLTf;
                                double TOTf;

                                POTf = Convert.ToDouble(POPf) + Convert.ToDouble(POf);
                                TETf = Convert.ToDouble(TEPf) + Convert.ToDouble(TEf);
                                WLTf = Convert.ToDouble(WLPf) + Convert.ToDouble(WLf);
                                PATf = Convert.ToDouble(PAPf) + Convert.ToDouble(PAf);
                                HLTf = Convert.ToDouble(HLPf) + Convert.ToDouble(HLf);
                                TOTf = Convert.ToDouble(POTf) + Convert.ToDouble(TETf) + Convert.ToDouble(WLTf) + Convert.ToDouble(PATf) + Convert.ToDouble(HLTf);
                                manhourf = manhourf + Convert.ToDouble(TotalManHoursf);
                                PO1f = PO1f + Convert.ToDouble(POf);
                                TE1f = TE1f + Convert.ToDouble(TEf);
                                WL1f = WL1f + Convert.ToDouble(WLf);
                                PA1f = PA1f + Convert.ToDouble(PAf);
                                HL1f = HL1f + Convert.ToDouble(HLf);
                                POT1f = POT1f + Convert.ToDouble(POTf);
                                TET1f = TET1f + Convert.ToDouble(TETf);
                                WLT1f = WLT1f + Convert.ToDouble(WLTf);
                                PAT1f = PAT1f + Convert.ToDouble(PATf);
                                HLT1f = HLT1f + Convert.ToDouble(HLTf);
                                TOT1f = TOT1f + Convert.ToDouble(TOTf);
                                totalf = totalf + Convert.ToDouble(TOTf);
                            }
                        }
                    }
                }
                //////////////////////////////////////////////////////////////////////////////////////////////////////////
                //System.Data.DataTable Dtbank = new System.Data.DataTable();
                System.Data.DataTable dkar = new System.Data.DataTable();
                System.Data.DataTable Dtbank = new System.Data.DataTable();
                System.Data.DataTable DtSUM = new System.Data.DataTable();
                System.Data.DataTable DtReport1 = new System.Data.DataTable();
                System.Data.DataTable DtSUM1 = new System.Data.DataTable();
                String pno = "", BOMRevNo = "", ProductName = "", BOMRevDate = "", CustName = "";
                DtReport1 = BL.MaterialCostReport("ank", txtProductNo.Text, "");
                Dtbank = BL.MaterialCostReport("Header", txtProductNo.Text, "");
                if (Dtbank.Rows.Count > 0)
                {
                     pno = Dtbank.Rows[0]["ProductNo"].ToString();
                     BOMRevNo = Dtbank.Rows[0]["BOMNo"].ToString();
                     ProductName = Dtbank.Rows[0]["ProductName"].ToString();
                     BOMRevDate = Dtbank.Rows[0]["BOMDate"].ToString();
                     CustName = Dtbank.Rows[0]["CustName"].ToString();
                }

                String HtmlStream1;
                HtmlStream1 = "<html><body><style type='text/css'>.lblcaptions{	font: bold small Verdana;}.mainTable{	background: #F7F6F3;	color: #333333;}</style><table class='mainTable' cellpadding='0' cellspacing='0' border='1' width='100%'>";
                HtmlStream1 += "<tr><td style='text-align:center; color:MediumBlue;' colspan=7'><b>Metal Forms Private Limited</b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;' colspan='7'><b> </b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; color:SteelBlue;' colspan='7'><b>COST DATA</b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;' colspan='7'><b> </b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; color:PaleVioletRed;' colspan='7'><b>ACTUAL </b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'><b>PRODUCT NO : </b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumSlateBlue;'>" + pno + "</td> ";
                //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'><b>Revision No : </b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumSlateBlue;'>" + BOMRevNo + "</td></tr> ";
                HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'><b>PRODUCT NAME: </b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumSlateBlue;'>" + ProductName + "</td> ";
                //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'><b>Revision Date  : </b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumSlateBlue;'>" + BOMRevDate + "</td></tr> ";
                HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'><b>CUSTOMER NAME : </b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumSlateBlue;'>" + CustName + "</td> ";
                // HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'><b>Page No:</b></td>";
                HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'> </td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; color:Gray ;' ><b>MATERIAL COST :</b></td></tr>";
                HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;'><b> </b></td></tr>";
                ////////////////////////////Rawmaterial////////////////////////////////////////////////

                double Recovery = 0;
                double ICC = 0;
                double TotalICC = 0;
                double PWCS = 0;
                double RMPR = 0;
                string SRMPR = "";
                
                System.Data.DataTable Dtbank1 = new System.Data.DataTable();
                System.Data.DataTable Dtbank2 = new System.Data.DataTable();
                System.Data.DataTable DtHeader = new System.Data.DataTable();
                System.Data.DataTable DtSUM2 = new System.Data.DataTable();
                System.Data.DataTable DtOffCut = new System.Data.DataTable();
                System.Data.DataTable DtFinished = new System.Data.DataTable();
                System.Data.DataTable DtMRPStd = new System.Data.DataTable();
                System.Data.DataTable DtICC = new System.Data.DataTable();
                System.Data.DataTable DtPWCS = new System.Data.DataTable();
                System.Data.DataTable Dtscrap = new System.Data.DataTable();
                System.Data.DataTable DtReport = new System.Data.DataTable();

                DtReport = BL.BOMReport("ank", txtProductNo.Text, "");
                DtHeader = BL.BOMReport("Header", txtProductNo.Text, "");
                DtSUM = BL.BOMReport("Tax", "", "");
                DtOffCut = BL.BOMReport("Offcut", txtProductNo.Text, "");
                DtFinished = BL.BOMReport("Finished", txtProductNo.Text, "");
                DtMRPStd = BL.BOMReport("MRPStd", txtProductNo.Text, "");
                DtICC = BL.BOMReport("ICC", txtProductNo.Text, "");
                DtPWCS = BL.BOMReport("PWCS", txtProductNo.Text, "");
                Dtscrap = BL.BOMReport("scrapwt", txtProductNo.Text, "");
                 
                //string pno = DtHeader.Rows[0]["ProductNo"].ToString();
                //string BOMRevNo = DtHeader.Rows[0]["BOMNo"].ToString();
                //string ProductName = DtHeader.Rows[0]["ProductName"].ToString();
                //string BOMRevDate = DtHeader.Rows[0]["BOMDate"].ToString();
                //string CustName = DtHeader.Rows[0]["CustName"].ToString();
                string FinishedWgt = "", MRPSTD = "", MRPSTDICC = "", MRPSTDPWCS = "", Finishedwt="";
                if (DtFinished.Rows.Count > 0)
                {
                    FinishedWgt = DtFinished.Rows[0]["FinishedWgt"].ToString();
                }
                if (DtMRPStd.Rows.Count > 0)
                {
                    MRPSTD = DtMRPStd.Rows[0]["MRPSTD"].ToString();
                }
                if (DtICC.Rows.Count > 0)
                {
                    MRPSTDICC = DtICC.Rows[0]["MRPSTDICC"].ToString();
                }
                if (DtPWCS.Rows.Count > 0)
                {
                    MRPSTDPWCS = DtPWCS.Rows[0]["MRPSTDPWCS"].ToString();
                }
                if (Dtscrap.Rows.Count > 0)
                {
                    Finishedwt = Dtscrap.Rows[0]["FinishedWeight"].ToString();
                }
                double Icc = 0;

                Icc = Convert.ToDouble(MRPSTDICC);
                for (int k1 = 0; k1 < DtReport.Rows.Count; k1++)
                {
                    double count = 0;
                    double s1 = 0;
                    double s2 = 0;
                    double tot = 0;
                    double Rawtot = 0;
                    double input = 0;
                    double finished = 0;
                    double Cost = 0;
                    double s3 = 0;
                    System.Data.DataTable DtBOPvalue = BL.BOMReport("BOPcost", txtProductNo.Text, "");
                    Dtbank1 = BL.BOMReport("Report", txtProductNo.Text, DtReport.Rows[k1]["MaterialCategory"].ToString());
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='17'><b></b></td></tr>";

                    string wcc = DtReport.Rows[k1]["MaterialCategory"].ToString();
                    //Session["wcc"] = wcc;
                    HtmlStream1 += "<tr><td style='text-align:left;color:MediumBlue;' ><b>" + wcc + "</b></td>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Green'><b>Part No</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Part Name</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Specification</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Standards</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Grades</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Length (mm)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Width (mm)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Thickness (mm)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Qty</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>UOM</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>NCPB</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Wt/Mtr (Kgs)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Blank Wt (Kgs)</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Offcut Wstg (%)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Input Wt (Kgs)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Finished Wt</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Rate / Kg (Rs)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Amount (Rs)</b></td></tr> ";

                    double fini = 0;
                    string SBopcost = "";
                    fini = Convert.ToDouble(FinishedWgt);

                    if (Dtscrap.Rows.Count > 0)
                    {
                         SBopcost = DtBOPvalue.Rows[0]["cost"].ToString();
                    }
                    if (Dtbank1.Rows.Count > 0)
                    {
                        for (int i1 = 0; i1 < Dtbank1.Rows.Count; i1++)
                        {

                            string PartNo = Dtbank1.Rows[i1]["PartNo"].ToString();
                            string PartName = Dtbank1.Rows[i1]["PartName"].ToString();
                            string MaterialCategory = Dtbank1.Rows[i1]["MaterialCategory"].ToString();
                            string Standard = Dtbank1.Rows[i1]["Standard"].ToString();
                            string Grade = Dtbank1.Rows[i1]["Grade"].ToString();
                            string Length = Dtbank1.Rows[i1]["Length"].ToString();
                            string Width = Dtbank1.Rows[i1]["Width"].ToString();
                            string dtQty = Dtbank1.Rows[i1]["dtQty"].ToString();
                            string UOM = Dtbank1.Rows[i1]["UOM"].ToString();
                            string NCPB = Dtbank1.Rows[i1]["NCPB"].ToString();
                            string FinishedWeight = Dtbank1.Rows[i1]["FinishedWeight"].ToString();
                            string Thickness = Dtbank1.Rows[i1]["Thickness"].ToString();
                            string Section = Dtbank1.Rows[i1]["SectionWeight"].ToString();

                            string Blank = Dtbank1.Rows[i1]["Blank"].ToString();
                            string BeforeTax = Dtbank1.Rows[i1]["Rate"].ToString();//DtSUM.Rows[0]["ForDestBeforeTax"].ToString();

                            string strRMType = Dtbank1.Rows[i1]["RMType"].ToString();
                            string Offcutwaste = Dtbank1.Rows[i1]["Offcutwaste"].ToString();

                            if (strRMType.ToString() == "CB")
                            {
                                s1 = 0;
                            }
                            else
                            {
                               // s1 = (Convert.ToDouble(Blank) * Convert.ToDouble(Offcutwaste) / 100);
                               s1 = Math.Round(Math.Round((Convert.ToDouble(Blank) * Convert.ToDouble(Offcutwaste) / 100), 4), 3, MidpointRounding.AwayFromZero);
               
                            }
                            s2 = s1 + (Math.Round(Convert.ToDouble(Blank), 3));
                            s3 = (Math.Round(Convert.ToDouble(FinishedWeight == "" ? "0" : FinishedWeight) * Convert.ToDouble(dtQty), 3));

                            HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' >" + PartNo + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + PartName + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + MaterialCategory + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + Standard + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + Grade + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Length + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Width + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Thickness + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + dtQty + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + UOM + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + NCPB + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Section + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Blank + "</td> ";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Offcutwaste + "</td> ";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + s2 + "</td> ";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + s3 + "</td> ";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + BeforeTax + "</td>";
                            tot = Math.Round(((Convert.ToDouble(s2)) * (Convert.ToDouble(BeforeTax))), 2);
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + tot + "</td></tr>";
                            count = count + Convert.ToDouble(Blank);
                            Rawtot = Rawtot + Convert.ToDouble(tot);
                            input = input + Convert.ToDouble(s2);

                            //fini = fini + Convert.ToDouble(Scripwt);
                        }
                    }
                    //double fini = input - Convert.ToDouble(Scripwt);
                    PWCS = Convert.ToDouble(Rawtot) * Convert.ToDouble(MRPSTDPWCS) / 100;
                    RMPR = Convert.ToDouble(PWCS) + Convert.ToDouble(Rawtot);
                    SRMPR = RMPR.ToString("F2");
                    double lay = input - count;
                    double pun = count - Convert.ToDouble(FinishedWgt);
                    double scrp = lay + pun;
                    HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'colspan='12'> </td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + count + "</td> ";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'></td> ";
                    string sinput = input.ToString("F3");
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + sinput + "</td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + fini + "</td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'colspan='2'></td> </tr>";
                    HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'colspan='15'> </td> ";
                    HtmlStream1 += "<td style='text-align:center;  color:Black ;'colspan='2'><b>Total Raw Material Cost:</b> </td>";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;color:Black'><b>" + Rawtot + "</b></td> </tr> ";

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='18'><b></b></td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='18'><b></b></td></tr>";
                    //HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='17'><b></b></td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>Total Blank Weight :  </b></td>";

                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + count + "</td> ";
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Finished Wt. : </b></td>";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + fini + "</td>   ";
                    //HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Layout Scrap Weight:</b></td> ";
                    string slay = lay.ToString("F3");
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + slay + "</td>";//finished
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;' colspan='12'> </td></tr>";

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>Total Input Weight:</b></td>";
                    sinput = input.ToString("F3");
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + sinput + "</td>";
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Punching & Trimming Scarp Weight :</b></td> ";
                    string spun = pun.ToString("F3");
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + spun + "</td>";//finished
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;' colspan='12'> </td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>Finished Component Weight. : </b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + fini + "</td>   ";
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Total Scrap Weight</b></td> ";
                    string sscrp = scrp.ToString("F3");
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + Math.Round(Convert.ToDouble(sscrp), 3) + "</td>";//finished
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='12'> </td></tr>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='14'> </td></tr>";

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>RM Cost (Rs.) : (Rs)</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + Rawtot + "</td> ";
                    finished = Convert.ToDouble(input) - Convert.ToDouble(FinishedWgt);


                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";

                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Layout Scrap Weight:</b></td> ";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" +  lay + "</td>";//finished
                    //HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Punching & Trimming Scarp Weight :</b></td> ";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + pun + "</td>";//finished
                    //HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Scrap Weight</b></td> ";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + scrp + "</td>";//finished
                    //HtmlStream1 += "<td style='text-align:left;  color:Black;'>Kgs </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Scrap Rate (Rs.):</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + MRPSTD + "</td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='13'> </td></tr>";

                    //HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>Process Wastage :</b></td>";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + MRPSTDPWCS + "</td> ";
                    //HtmlStream1 += "<td style='text-align:left;  color:Black;'>%</td>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b></b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'></td> ";
                    HtmlStream1 += "<td style='text-align:left;  color:Black;'></td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";


                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Scrap Rate (Rs.):</b></td>";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + MRPSTD + "</td>";
                    Cost = Math.Round(Convert.ToDouble(scrp), 3) * Convert.ToDouble(MRPSTD);
                    string SCost = Cost.ToString("F2");
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Scrap Cost (Rs.):</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + SCost + "</td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='13'> </td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>RM Cost</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + Rawtot + "</td> ";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";

                    //Cost = Convert.ToDouble(scrp) * Convert.ToDouble(MRPSTD);
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:Black'><b>Scrap Cost (Rs.):</b></td>";
                    //HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + Cost + "</td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='15'> </td></tr>";
                    Recovery = Convert.ToDouble(Rawtot) - Convert.ToDouble(Cost);
                    string SRecovery = Recovery.ToString("F2");
                    string strIccPer = Icc.ToString();
                    ICC = (Convert.ToDouble(Recovery) * Icc / 100) * 2;
                    string SICC = ICC.ToString("F2");
                    TotalICC = Convert.ToDouble(Recovery) + Convert.ToDouble(ICC);
                    string STotalICC = TotalICC.ToString("F2");
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='18'><b></b></td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'colspan='18'><b></b></td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>RM Cost after Scrap Recovery (Rs.) : </b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + SRecovery + "</td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='16'> </td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black'><b>ICC for 2 months @ " + strIccPer + " % / month:</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  color:Black;'>" + SICC + "</td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='16'> </td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Black '><b>Total RM Cost Including ICC (Rs.):</b></td>";
                    HtmlStream1 += "<td style='text-align:Right;  background-color:Yellow;'><b>" + STotalICC + "</b></td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'colspan='16'> </td></tr>";
                  //  Session["TotalICC"] = STotalICC;
                    /////////////////////////////////////////////////////////end/////////////////////////////
                    //HtmlStream1 += "<tr><td style='text-align:center;  color:MediumBlue ;'><b>RAW MATERIAL : </b></td> ";
                    HtmlStream1 += "<td style='text-align:center;  color:Black ;'colspan='5'><b> Total RM Cost Including ICC (Rs.) (A)</b></td>";
                    string value = STotalICC;// Session["TotalICC"].ToString();

                    HtmlStream1 += "<td style='text-align:center;  background-color:Yellow;color:Blue'><b>" + value + "</b></td></tr>";
                    ///////////////////////////////////////////////////////////////////////////////////////////
                    string SessionRAWMatValue;
                    SessionRAWMatValue = value;
                  //  Session["RAWMatValue"] = value;
                   // Session["TotalICC"] = "";

                    double amtoto = 0;
                    double amtot1 = 0;
                    for (int k = 0; k < DtReport1.Rows.Count; k++)
                    {
                        Dtbank2 = BL.MaterialCostReport("Bought", txtProductNo.Text, DtReport1.Rows[k]["MaterialCategory"].ToString());
                        HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'></td></tr>";
                        string wcc1 = DtReport1.Rows[k]["MaterialCategory"].ToString();
                        HtmlStream1 += "<tr><td style='text-align:left;color:MediumBlue;' ><b>" + wcc1 + "</b></td>";
                        HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Green'><b>Part No</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Part Name</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>UOM</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Qty</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Input Wt (Kgs)</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Unit Rate (Rs)</b></td> ";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Amount (Rs)</b></td></tr>  ";

                        double amtot = 0;

                        for (int i = 0; i < Dtbank2.Rows.Count; i++)
                        {
                            string PartNo = Dtbank2.Rows[i]["PartNo"].ToString();
                            dkar = BL.MaterialCostReport("UNITRATE", PartNo, "");
                            string PartName = Dtbank2.Rows[i]["PartName"].ToString();
                            string UOM = Dtbank2.Rows[i]["UOM"].ToString();
                            string Qty = Dtbank2.Rows[i]["Qty"].ToString() == "" ? "0" : Dtbank2.Rows[i]["Qty"].ToString();
                            string unitrate = Dtbank2.Rows[i]["UnitRate"].ToString() == "" ? "0" : Dtbank2.Rows[i]["UnitRate"].ToString();//dkar.Rows[0]["TtlAmtBeforeMODVAT"].ToString();
                            //string Grade = Dtbank.Rows[i]["Grade"].ToString();
                            //string Length = Dtbank.Rows[i]["Length"].ToString();
                            //string Width = Dtbank.Rows[i]["Width"].ToString();

                            HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' >" + PartNo + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + PartName + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + UOM + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Qty + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + "0" + "</td>";
                            if (unitrate != "")
                            {
                                HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + unitrate + "</td>";
                            }
                            else
                            {
                                unitrate = "0";
                                HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + unitrate + "</td>";
                            }

                            double Amount = 0;
                            Amount = Math.Round((Convert.ToDouble(Qty) * Convert.ToDouble(unitrate)), 2);
                            amtot = amtot + Amount;
                            amtoto = amtoto + amtot;
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Amount + "</td></tr>";

                        }
                        string totalname = "";
                        if (wcc1 == "Bought Out Components")
                        {
                            totalname = "Total Boughtout Cost (B)";
                        }
                        else if (wcc1 == "Direct Consumables")
                        {
                            totalname = "Total Direct Consumable Cost (C)";
                        }
                        else if (wcc1 == "Variable Consumables")
                        {
                            totalname = "Total Variable Consumable Cost (D)";
                        }
                        HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;' colspan=6'><b>" + totalname + "</b></td>";



                        HtmlStream1 += "<td style='text-align:Right; background-color:GhostWhite;'>" + amtot + "</td></tr>";
                        amtot1 = amtot1 + amtot;
                    }

                    string SessionA;
                    amtoto = amtot1 + Convert.ToDouble(SessionRAWMatValue.ToString());
                    SessionA = amtoto.ToString();
                  //  Session["A"] = amtoto;
                    HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;' colspan=6'><b>(A1) Total Material Cost : ( A+B+C+D )</b></td>";
                    HtmlStream1 += "<td style='text-align:Right; background-color:yellow;color:blue'><b>" + amtoto + "</b></td></tr>";

                    ////////////////////////////////////END/////////////////////////////////
                    HtmlStream1 += "<tr><td style='text-align:center; color:Gray ;' ><b>CONVERSION COST :</b></td></tr>";

                    HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;'><b>Core Process Cost </b></td></tr> ";

                    System.Data.DataTable DtEmpty = new System.Data.DataTable();
                    System.Data.DataTable Dtbop = BL.insertBillofprocess("SS", txtProductNo.Text, "", "", "", "", "", Dtbank, DtEmpty, "", 1, 1, "");
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Green'><b>Part No</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Part Name</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Process Details</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Machine Name</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Qty</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>UOM</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Unit Rate (Rs)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Cost (Rs.)</b></td></tr>  ";
                    double totalofbop = 0;
                    for (int bp = 0; bp < Dtbop.Rows.Count; bp++)
                    {
                        string partnumber = Dtbop.Rows[bp]["PartNo"].ToString();
                        string partname = Dtbop.Rows[bp]["PartName"].ToString();
                        string operation = Dtbop.Rows[bp]["OperationName"].ToString();
                        string qty = Dtbop.Rows[bp]["offval1"].ToString();
                        string cost = Dtbop.Rows[bp]["LabourCost"].ToString();
                        string sunitrate = Dtbop.Rows[bp]["unitrate"].ToString();

                        string MachineCode = Dtbop.Rows[bp]["MachineCode"].ToString();
                        string MachineName = Dtbop.Rows[bp]["MachineName"].ToString();
                        string UOM = Dtbop.Rows[bp]["UOM"].ToString();

                        double dunitrate = sunitrate == "" ? 0 : Convert.ToDouble(sunitrate);

                        double dqty = qty == "" ? 0 : Convert.ToDouble(qty);
                        double dcost = cost == "" ? 0 : Convert.ToDouble(cost);
                        double tcost = dunitrate * dqty;
                        string scost = tcost.ToString("F2");
                        totalofbop = totalofbop + tcost;

                        HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' >" + partnumber + "</td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + partname + "</td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + operation + "</td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + MachineName + "</td>";
                        HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + qty + "</td> ";
                        HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + UOM + "</td>";
                        HtmlStream1 += "<td style='text-align:right; width:25%;background-color:GhostWhite'>" + dunitrate + "</td> ";
                        HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + scost + "</td></tr>";
                    }
                    string stotalofbop = totalofbop.ToString("F2");

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'></td>";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite';colspan='3'>Total Core Process Cost (E)</td> ";

                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:yellow;color:blue'>" + stotalofbop + "</td></tr>";

                    if (SBopcost == "")
                    {
                        SBopcost = "0";
                    }
                    double totinhouse = Convert.ToDouble(phoscost) + Convert.ToDouble(paintcost) + bakingcost + Convert.ToDouble(stotalofbop);

                    System.Data.DataTable DtExternal = new System.Data.DataTable();
                    DtExternal = BL.MaterialCostReport("External", txtProductNo.Text, "");
                    string SessionTotal="0";
                    string ssumofexternal = "";
                    if (DtExternal.Rows.Count > 0)
                    {
                        ssumofexternal = DtExternal.Rows[0]["sum"].ToString();
                        double dsumofexternal = Convert.ToDouble(ssumofexternal);
                        string Total = "";
                        if (dsumofexternal > 0)
                        {
                            HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;'><b> </b></td></tr>";
                            HtmlStream1 += "<tr><td style='text-align:center;  color:MediumBlue;' colspan='4'><b>EXTERNAL SUBCONTRACT LABOUR :</b></td></tr>";
                            HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Green'><b>Part No</b></td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Part Name</b></td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Process Details</b></td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Qty</b></td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>UOM</b></td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Unit Rate (Rs)</b></td> ";
                            HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Cost (Rs.)</b></td></tr>  ";
                            for (int j = 0; j < DtExternal.Rows.Count; j++)
                            {
                                string PartNo = DtExternal.Rows[j]["PartNo"].ToString();
                                string PartName = DtExternal.Rows[j]["PartName"].ToString();
                                string Processes = DtExternal.Rows[j]["Processes"].ToString();
                                string Qty = DtExternal.Rows[j]["Qty"].ToString();

                                string UOM = DtExternal.Rows[j]["UOM"].ToString();
                                string UnitRate = DtExternal.Rows[j]["UnitRate"].ToString();
                                string unit = DtExternal.Rows[j]["ProcessCost"].ToString();

                                HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' >" + PartNo + "</td>";
                                HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + PartName + "</td>";
                                HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + Processes + "</td>";
                                HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Qty + "</td> ";
                                HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + UOM + "</td> ";
                                HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + UnitRate + "</td>";
                                HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + unit + "</td></tr>";

                            }
                            System.Data.DataTable Dtsum = new System.Data.DataTable();
                            Dtsum = BL.MaterialCostReport("sumExt", txtProductNo.Text, "");
                            Total = Dtsum.Rows[0]["Total1"].ToString();
                            SessionTotal = Total;
                          //  Session["Total"] = Total;
                            HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite'></td></tr>";
                            HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'> </td>";
                            HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                            HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                            HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                            HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                            HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'><b>External subcontract cost (F)</b> </td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Total + "</td></tr>";

                        }
                    }
                    string SessionTotalInt="0";

                    System.Data.DataTable DtInternal = new System.Data.DataTable();
                    DtInternal = BL.MaterialCostReport("Internal", txtProductNo.Text, "");
                    if (DtInternal.Rows.Count > 0)
                    {
                        string Sinternalsum = DtInternal.Rows[0]["sum"].ToString();
                        double dsinternalsum = Convert.ToDouble(Sinternalsum);
                        string TotalInt = "0";


                        HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;'><b> </b></td></tr>";
                        HtmlStream1 += "<tr><td style='text-align:center;  color:MediumBlue;';colspan='4'><b>INTERNAL SUBCONTRACT LABOUR :</b></td></tr>";
                        HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:Green'><b>Part No</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Part Name</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Process Details</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Qty</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>UOM</b></td>";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Unit Rate (Rs)</b></td> ";
                        HtmlStream1 += "<td style='text-align:left; width:25%;color:Green'><b>Cost (Rs.)</b></td></tr>  ";
                        for (int j = 0; j < DtInternal.Rows.Count; j++)
                        {

                            string PartNo = DtInternal.Rows[j]["PartNo"].ToString();
                            string PartName = DtInternal.Rows[j]["PartName"].ToString();
                            string Processes = DtInternal.Rows[j]["Processes"].ToString();
                            string Qty = DtInternal.Rows[j]["Qty"].ToString();

                            string UOM = DtInternal.Rows[j]["UOM"].ToString();
                            string UnitRate = DtInternal.Rows[j]["UnitRate"].ToString();
                            string unit = DtInternal.Rows[j]["ProcessCost"].ToString();



                            HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' >" + PartNo + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + PartName + "</td>";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + Processes + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + Qty + "</td> ";
                            HtmlStream1 += "<td style='text-align:left; width:25%;background-color:GhostWhite'>" + UOM + "</td> ";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + UnitRate + "</td>";
                            HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + unit + "</td></tr>";

                        }

                        System.Data.DataTable Dtsum1 = new System.Data.DataTable();
                        Dtsum1 = BL.MaterialCostReport("sum1", txtProductNo.Text, "");
                        TotalInt = Dtsum1.Rows[0]["Total"].ToString();
                        TotalInt = "0";
                        SessionTotalInt = TotalInt;
                       // Session["TotalInt"] = TotalInt;

                        HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite'></td></tr>";
                        HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'> </td>";
                        HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                        HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                        HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                        HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                        HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> <b>Internal Subc ontract Cost (G)</b></td>";
                        HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite'>" + TotalInt + "</td></tr>";
                    }

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;colspan='1' background-color:GhostWhite '  ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:SADDLEBROWN';colspan='4'><b>A2 -> MRP Total Conversion Cost(Without Over Head) (E+F+G)</b></td> ";
                    string Total1 = SessionTotal.ToString() == "" ? "0" : Convert.ToString(SessionTotal.ToString());
                    if (Total1 == "")
                    {
                        Total1 = "0";
                    }
                    string Totalint = SessionTotalInt.ToString() == null ? "0" : Convert.ToString(SessionTotalInt);

                    System.Data.DataTable dtprocesover = BL.MaterialCostReport("ProcessOverHead", txtProductNo.Text, "");
                    string stringprocessover = dtprocesover.Rows[0]["MRPSTD"].ToString();
                    double dblProcessOver = Convert.ToDouble(stringprocessover);

                    double ab = Convert.ToDouble(Totalint) + Convert.ToDouble(Total1) + totinhouse;

                    double dblOverHead = (ab * (dblProcessOver / 100));

                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite;colspan='1'>" + ab + "</td> ";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:SADDLEBROWN';colspan='4'><b>Overhead Cost @" + stringprocessover + " % on Conversion Cost</b></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite;colspan='1'>" + dblOverHead + "</td> ";

                    /**/
                    System.Data.DataTable Dttoolmaintain = BL.MaterialCostReport("TMC", txtProductNo.Text, "");
                    if (Dttoolmaintain.Rows.Count > 0)
                    {
                         toolmaintiainpercentage = Dttoolmaintain.Rows[0]["MRPStd"].ToString();
                    }
                    else
                    {
                         toolmaintiainpercentage = "0.00";

                    }
                    double dtoolmaintiainpercentage = Convert.ToDouble(toolmaintiainpercentage);
                    double dttoolmaintainpercent = (ab * dtoolmaintiainpercentage) / 100;
                    double ab1 = ab + dblOverHead + dttoolmaintainpercent;
                    string SessionB;
                    //Session["B"] = ab1;
                    SessionB = ab1.ToString();
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:SADDLEBROWN';colspan='4'><b>Tool maintenance Cost " + dtoolmaintiainpercentage + "% on Conversion Cost</b></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite;colspan='1'>" + dttoolmaintainpercent + "</td> ";
                    /**/

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:SADDLEBROWN';colspan='4'><b>MRP Total Conversion Cost(With Over Head):(H)</b></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite;colspan='1'>" + ab1 + "</td></tr> ";

                    /**/
                    System.Data.DataTable Dtrejectionper = BL.MaterialCostReport("ROM", "", "");
                    //string Srejectionpercentage = Dtrejectionper.Rows[0]["MRPStd"].ToString();
                    if (Dtrejectionper.Rows.Count > 0)
                    {
                        Srejectionpercentage = Dtrejectionper.Rows[0]["MRPStd"].ToString();
                    }
                    else
                    {
                        Srejectionpercentage = "0.00";

                    }
                    double drejectionpercentage = Convert.ToDouble(Srejectionpercentage);
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;background-color:GhostWhite' ></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:SADDLEBROWN';colspan='4'><b>A3->Rejection " + drejectionpercentage + "% on Material+ Conversion cost (A1+A2)</b></td> ";
                    double a1a2 = ((amtoto + ab) * drejectionpercentage) / 100;

                    string sa1a2 = a1a2.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:GhostWhite;colspan='1'>" + sa1a2 + "</td></tr> ";
                    /**/



                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:#ff6600';colspan='2'><b>TOTAL COST:</b></td> ";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066>( A1+A3+H )</td>";

                    string Markup = "";
                    string Finance = "";
                    string PCOST = "";
                    string TRCOST = "";

                    Double Markupd = 0;
                    Double Financed = 0;
                    Double PCOSTd = 0;
                    Double TRCOSTd = 0;
                    Double totPCPTR = 0;
                    Dtank = BL.MaterialCostReport("MARKUP", txtProductNo.Text, "");
                    Dtank1 = BL.MaterialCostReport("Finance", txtProductNo.Text, "");
                    Dtank2 = BL.MaterialCostReport("PCOST", txtProductNo.Text, "");
                    Dtbank = BL.MaterialCostReport("TRCOST", txtProductNo.Text, "");
                    if (Dtank2.Rows.Count > 0)
                    {
                        PCOST = Dtank2.Rows[0]["totcost"].ToString();
                        PCOSTd = Math.Round(Convert.ToDouble(PCOST), 2);
                    }
                    else
                    {
                        PCOST = "0";
                        PCOSTd = Math.Round(Convert.ToDouble(PCOST), 2);
                    }


                    if (Dtbank.Rows.Count > 0)
                    {
                        TRCOST = Dtbank.Rows[0]["TransCostTotal"].ToString();
                        TRCOSTd = Math.Round(Convert.ToDouble(TRCOST), 2);
                    }
                    else
                    {
                        TRCOST = "0";
                        TRCOSTd = Convert.ToDouble(TRCOST);
                    }


                    if (Dtank.Rows.Count > 0)
                    {
                        Markup = Dtank.Rows[0]["MRPSTDICC"].ToString();
                        Markupd = Convert.ToDouble(Markup);
                    }
                    else
                    {
                        Markup = "0";
                        Markupd = Convert.ToDouble(Markup);
                    }


                    if (Dtank1.Rows.Count > 0)
                    {
                        Finance = Dtank1.Rows[0]["MRPSTDICC"].ToString();
                        Financed = Convert.ToDouble(Finance);
                    }
                    else
                    {
                        Finance = "0";
                        Financed = Convert.ToDouble(Finance);
                    }

                    //HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    //double ABF = Convert.ToDouble(value) +ab1;
                    double ABF = Convert.ToDouble(SessionA.ToString()) + Convert.ToDouble(SessionB.ToString()) + a1a2;
                    string sa1a3h = ABF.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right;  color:MediumOrchid;'>" + sa1a3h + "</td></tr>";


                    HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'> </td>";

                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b>Mark-up @" + Markup + " %</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    double MUP = 0;
                    string SessionMUP;
                    if (Markupd != 0)
                    {
                        MUP = ABF * Markupd / 100;
                        SessionMUP = MUP.ToString();// Session["MUP"] = MUP;
                    }
                    else
                    {
                        MUP = ABF;
                        SessionMUP = MUP.ToString();// Session["MUP"] = MUP;
                    }
                    string smup = MUP.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + smup + "</td></tr> ";

                    /**/
                    HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'>TOTAL COST : (Excl. Packing & Transport)(B) </td>";
                    double Excl = ABF + MUP;
                    string sExcl = Excl.ToString("F2");
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b></b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + sExcl + "</td></tr> ";

                    /**/


                    HtmlStream1 += "<tr><td style='text-align:center;  color:MediumOrchid;'> </td>";

                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b>Packing Cost</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    //HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + PCOSTd + "</td></tr> ";
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b>Transport Cost</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    // HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + TRCOSTd + "</td></tr> ";

                    /**/
                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b>Component Cost With packing and transport</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    // HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    double dcompcostwpat = Excl + TRCOSTd + PCOSTd;
                    string sddcompcostwpat = dcompcostwpat.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + sddcompcostwpat + "</td></tr> ";
                    /**/
                    totPCPTR = PCOSTd + TRCOSTd + ABF;
                    string stotpcptr = totPCPTR.ToString("F2");


                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'color:#8f0066><b>Finance Cost @" + Finance + " % p.m for 2 months</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='3'></td> ";
                    // HtmlStream1 += "<td style='text-align:left; width:25%;color:#ff6600';colspan='1'></td> ";
                    //Financed = Financed * Financed;
                    Financed = ((dcompcostwpat * Convert.ToDouble(Finance)) / 100) * 2;
                    string sFinished = Financed.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right; width:25%;colspan='1'>" + sFinished + "</td></tr> ";

                    HtmlStream1 += "<tr><td style='text-align:left; width:25%;color:#ff6600';><b>Selling Price (Rs.):</b></td> ";
                    HtmlStream1 += "<td style='text-align:center; colspan='2'; color:MediumOrchid;'><b>FOR Destination : Packed : Bare Metal</b></td>";
                    HtmlStream1 += "<td style='text-align:center;  color:MediumOrchid;'> </td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'></td>";
                    HtmlStream1 += "<td style='text-align:left; width:25%;colspan='1'></td>";
                    // HtmlStream1 += "<td style='text-align:left; width:25%;colspan='3'></td>";
                    double Summfinal = MUP + Financed + totPCPTR;
                    string SSummfinal = Summfinal.ToString("F2");
                    HtmlStream1 += "<td style='text-align:Right; width:25%;background-color:yellow;color:blue';colspan='1'><b>" + SSummfinal + "</b></td></tr></table>";


                    HtmlStream1 += "<table cellpadding='0' cellspacing='0' border='1' width='50%'>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:10%;background-color:GhostWhite'></td></tr>";
                    HtmlStream1 += "<tr><td style='text-align:left;color:MediumBlue;' ><b>Packing Components</b></td>";
                    HtmlStream1 += "<tr><td style='text-align:left; width:10%;color:Green'><b>Part No</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:10%;color:Green'><b>Part Name</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:10%;color:Green'><b>Qty</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:10%;color:Green'><b>UOM</b></td>";
                    HtmlStream1 += "<td style='text-align:left; width:10%;color:Green'><b>Unit Rate (Rs)</b></td> ";
                    HtmlStream1 += "<td style='text-align:left; width:10%;color:Green'><b>Amount (Rs)</b></td></tr>  ";

                    for (int i = 0; i < Dtank2.Rows.Count; i++)
                    {
                        string PartNo = Dtank2.Rows[i]["PartNo"].ToString();
                        string PartName = Dtank2.Rows[i]["PartName"].ToString();
                        string UOM = Dtank2.Rows[i]["UOM"].ToString();
                        string Qty = Dtank2.Rows[i]["Qty"].ToString();
                        string unitrate = Dtank2.Rows[i]["Rate"].ToString();
                        string Amount = Dtank2.Rows[i]["Amount"].ToString();

                        HtmlStream1 += "<tr><td style='text-align:left; width:10%;background-color:GhostWhite' >" + PartNo + "</td>";
                        HtmlStream1 += "<td style='text-align:left; width:10%;background-color:GhostWhite'>" + PartName + "</td>";
                        HtmlStream1 += "<td style='text-align:Right; width:10%;background-color:GhostWhite'>" + Qty + "</td>";
                        HtmlStream1 += "<td style='text-align:left; width:10%;background-color:GhostWhite'>" + UOM + "</td>";

                        if (unitrate != "")
                        {
                            HtmlStream1 += "<td style='text-align:Right; width:10%;background-color:GhostWhite'>" + unitrate + "</td>";
                        }
                        else
                        {
                            unitrate = "0";
                            HtmlStream1 += "<td style='text-align:Right; width:10%;background-color:GhostWhite'>" + unitrate + "</td>";
                        }
                        HtmlStream1 += "<td style='text-align:Right; width:10%;background-color:GhostWhite'>" + Amount + "</td></tr>";
                    }

                    HtmlStream1 += "<tr><td style='text-align:center; background-color:GhostWhite;' colspan=5'><b>Total Packing Cost</b></td>";

                    HtmlStream1 += "<td style='text-align:Right; background-color:GhostWhite;background-color:yellow;'>" + PCOSTd + "</td></tr>";

                    HtmlStream1 += "</body></html>";

                    //string currdate = System.DateTime.Now.ToString("MM-dd-yyyy");
                    //// System.IO.StreamWriter file = new System.IO.StreamWriter("c:\\Billofmaterial" + currdate + ".xls");
                    //System.IO.StreamWriter file = new System.IO.StreamWriter(Server.MapPath("~\\Reports\\MaterialCostReport -" + Session["UserId"] + ".xls"));
                    //file.WriteLine(HtmlStream1);
                    //file.Close();
                    ////Process.Start("c:\\Billofmaterial" + currdate + ".xls");
                    ////Process.Start(Server.MapPath("~\\Reports\\MaterialCostReport -" + Session["UserId"] + ".xls"));
                    //Response.Redirect(Server.MapPath("~\\Reports\\MaterialCostReport -" + Session["UserId"] + ".xls"));
                    Random rnd = new Random();
                    string currdate = System.DateTime.Now.ToString("MM-dd-yyyy")+rnd.Next().ToString();
                    string ReportPathName = "";
                    ReportPathName = Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath);
                    System.IO.StreamWriter file = new System.IO.StreamWriter(ReportPathName + "\\CostingReports\\ProductCostReport -" + currdate.ToString() + ".xls");

                    file.WriteLine(HtmlStream1);
                    file.Close();
                    //Microsoft.Office.Interop.Excel.Application ExcelApp=new Microsoft.Office.Interop.Excel.Application();
                    //Microsoft.Office.Interop.Excel.Workbook ExcelWorkBook=new Microsoft.Office.Interop.Excel.Workbook();
                    //ExcelWorkBook.Open(ReportPathName+"\\Reports\\ProductCostReport -" + currdate.ToString() + ".xls");


                    ProcessStartInfo startInfo = new ProcessStartInfo(ReportPathName + "\\CostingReports\\ProductCostReport -" + currdate.ToString() + ".xls");
                   Process.Start(startInfo);

                    //Response.Redirect("~\\Reports\\ProductCostReport -" + Session["UserId"] + ".xls");

                }
            }
        }
    }
}



            
      