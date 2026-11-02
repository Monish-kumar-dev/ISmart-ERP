using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmSCInsp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        //ReportDocument RptOut = new ReportDocument();
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";

        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DTCondAcptAllocate = new DataTable();
        DataTable DTCondAcptData = new DataTable();
        DataTable DTAcptData = new DataTable();
        DataRow DRow1;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRowAcpt;
        string Approve = "";
        DataRow DRowCondAcpt;
        private ReportDocument RptOut;
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmSCInsp(string Grnno = "", string Itemcode = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtItem1.ForeColor = Color.Gray;
            txtItem1.Text = "Press F1 For Help";
            this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
            this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
            txtSupplier1.ForeColor = Color.Gray;
            txtSupplier1.Text = "Press F1 For Help";
            this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
            this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
            TxtInsp1.ForeColor = Color.Gray;
            TxtInsp1.Text = "Press F1 For Help";
            this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
            this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
            txtGrn1.ForeColor = Color.Gray;
            txtGrn1.Text = "Press F1 For Help";
            this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
            this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            txtLocation1.ForeColor = Color.Gray;
            txtLocation1.Text = "Press F1 For Help";
            this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
            this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            if (!String.IsNullOrEmpty(Grnno))
            {
                Approve = "1";
                DataTable ds = new DataTable();
                ds = BL.Inspselect("FillPendingGroupNotification", Grnno, Itemcode, "", "", "", "", "", "", "", "", "", "");
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    TxtPendingGrn.Clear(); TxtInspQty.Clear();
                    //PnlPendingGRN.Visible = false;
                    //PnlPendingGRN.SendToBack();
                    TxtLocationCode.Text = ds.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", TxtLocationCode.Text);
                    TxtGrnNo.Text = Grnno;
                    TxtGrnDt.Text = ds.Rows[0]["SCGrnDate"].ToString();
                    TxtSCCode.Text = ds.Rows[0]["SubContCode"].ToString();
                    TxtSCName.Text = ds.Rows[0]["SubContName"].ToString();
                    TxtPartCode.Text = ds.Rows[0]["RetItemCode"].ToString();
                    txtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", ds.Rows[0]["RetItemCode"].ToString());
                    TxtPartName.Text = ds.Rows[0]["RetItemName"].ToString();
                    String Inspection = SW.SWGet_Name("SCInspection", "Tbl_QualitySettingScreen", "1", "1");
                    if (Inspection == "1")
                    {
                        TxtJobCardNo.Text = ds.Rows[0]["SCGrnNo"].ToString();
                    }
                    else
                    {
                        TxtJobCardNo.Text = ds.Rows[0]["JobCardNo"].ToString();
                    }

                    TxtSCDCNo.Text = SW.SWGet_Name("scdcno", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text);
                    //TxtSCDCDate.Text = Convert.ToDateTime(SW.SWGet_Name("scdcdate", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text)).ToString("dd/MM/yyyy");
                    string a = SW.SWGet_Name("scdcdate", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text);

                    if (a == "")
                    {
                        TxtSCDCDate.Text = "";
                    }
                    else
                    {
                        TxtSCDCDate.Text = (Convert.ToDateTime(a).ToString("dd/MM/yyyy"));
                    }


                    //txtProcessType.Text = SW.SWGet_NameThree("ProcessType", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "JobCardNo", TxtJobCardNo.Text, "RetItemCode", TxtPartCode.Text);
                    txtProcessType.Text = ds.Rows[0]["ProcessType"].ToString();
                    if (txtProcessType.Text == "")
                    {
                        MessageBox.Show("Process Type Should Be Must", SW.strCompanyName);
                        return;
                    }

                    if (Convert.ToString(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text)) == "")
                    {
                        TxtJobCardDt.Text = "";
                    }
                    else
                    {
                        TxtJobCardDt.Text = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", TxtJobCardNo.Text)).ToString("dd/MM/yyyy");
                    }
                    TxtRecvQty.Text = ds.Rows[0]["RecQuantity"].ToString();
                    TxtPendingGrn.Text = ds.Rows[0]["PndQty"].ToString();
                    TxtUom.Text = SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", TxtPartCode.Text);
                    TxtCategory.Text = SW.SWGetTblFld("Category", "ViwItemAllDetails ", "ItemCode", TxtPartCode.Text, "", "", "", "");
                    DisplayPartSpec(TxtPartCode.Text);
                    digit();
                    TxtInspQty.Focus();
                    DataSet DS = new DataSet();
                    DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                    int rownew = DS.Tables[0].Rows.Count;
                    if (rownew > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                        {

                            PnlInspParameters.Visible = true;
                            groupBox2.Visible = false;

                            DataTable InspParam = new DataTable();
                            TxtRecvQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                            Double QQty = 0;
                            InspParam = BL.Inspselect("FillITEMPARA", TxtPartCode.Text, "", "", "", "", "", "", "", "", "", "", "");

                            flexparameters.Rows.Count = 2;
                            flexparameters.Rows.Fixed = 2;
                            flexparameters.Cols.Count = 0;
                            flexparameters.Cols.Count += 1;
                            flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                            flexparameters.Cols.Count += 1;
                            flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                            if (InspParam.Rows.Count > 0)
                            {
                                for (int i = 0; i < InspParam.Rows.Count; i++)
                                {
                                    flexparameters.Cols.Count += 1;
                                    flexparameters[0, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Characterstics"].ToString();
                                    flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Tolerancemax"].ToString() + "|" + InspParam.Rows[i]["Tolerancemin"].ToString();

                                }
                            }
                            if (Convert.ToDouble(Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value)) > 0)
                            {
                                QQty = Convert.ToDouble(Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value));
                                for (int k = 0; k < QQty; k++)
                                {
                                    flexparameters.Rows.Count += 1;
                                    flexparameters[flexparameters.Rows.Count - 1, 1] = "P" + Convert.ToString(k + 1);

                                }
                            }
                            SW.SWRowHeaderNocomp(flexparameters);

                        }

                        else
                        {
                            PnlInspParameters.Visible = false;
                        }
                    }

                    //}
                    //else
                    //{
                    //    MessageBox.Show("This GRN No" + " " + Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) + " is blocked", SW.strCompanyName);
                    //}
                }
            }
        }

        private void FrmSCInsp_Load(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    CmbToolFlowProcess.Visible = true;
                    LBlToolFlowpR.Visible = true;

                }
                else
                {
                    CmbToolFlowProcess.Visible = false;
                    LBlToolFlowpR.Visible = false;
                }
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
                CodeGen();
                //FillGrid1();
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdSCInsp);
                SW.SWGridColor(GrdRework);
                SW.SWGridColor(GrdReject);
                SW.SWGridColor(GrdRecp1);
                SW.SWRowHeaderNo(GrdSCInsp);
                SW.SWRowHeaderNo(GrdRework);
                SW.SWRowHeaderNo(GrdReject);
                SW1.DatePickerValidation(DTP1);
                SW.SWRowHeaderNo(GrdRecp1);
                GrbRej.Visible = false;
                GrbRework.Visible = false;
                SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                SW.SWFormButtonStatus(this, "");
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.AccyearValidation(TxtFrom, TxtTo, Dtp5, Dtp6);

                DtData1.Columns.Add(new DataColumn("InspNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("TobeProduceTo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add("VendorCode", typeof(String));

                
                DtData2.Columns.Add(new DataColumn("InspNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("Type1", typeof(string)));
                DtData2.Columns.Add("OPCode", typeof(String));
                DtData2.Columns.Add("OPName", typeof(String));
                DtData2.Columns.Add("VendorCode", typeof(String));

                DTCondAcptData.Columns.Add(new DataColumn("CondAcptINSPNO", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptREASONCODE", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptQTY", typeof(String)));
                DTCondAcptData.Columns.Add(new DataColumn("CondAcptSLNO", typeof(int)));

                DtData3.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData3.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

                TxtInsp1.Text = MdlAuto.StrUserName;
                TxtInspBy.Text = MdlAuto.StrUserName;
                digit();
                TxtInspBy.Text = MdlAuto.StrUserName;

                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                    {
                        PnlInspParameters.Visible = true;
                        groupBox2.Visible = false;
                    }
                    else
                    {
                        PnlInspParameters.Visible = false;
                    }
                }
                else
                {
                    PnlInspParameters.Visible = false;
                    groupBox2.Visible = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmSCInsp_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void digit()
        {
            try
            {
                if (TxtAccptQty.Text == "") TxtAccptQty.Text = "0";
                if (TxtRejQty.Text == "") TxtRejQty.Text = "0";
                if (TxtRewQty.Text == "") TxtRewQty.Text = "0";
                if (TxtScrab.Text == "") TxtScrab.Text = "0";
                if (TxtPendingGrn.Text == "") TxtPendingGrn.Text = "0";
                if (TxtInspQty.Text == "") TxtInspQty.Text = "0";
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Flagtype = "";
                if (StrAction == "Save")
                {
                    Flagtype = "Insert";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Update")
                {
                    Flagtype = "Update";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Delete")
                {
                    Flagtype = "Delete";
                    InsertTable(Flagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_SCInspHD", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyr", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtInspNo.Text = "SCIN" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                        TxtInspDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                     ////   DTP1.Value = DateTime.Now;
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtInspDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Flagtype)
        {
            try
            {
                if (StrAction == "Save")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_SCInspHD", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyr", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtInspNo.Text = "SCIN" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("InspNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("Character", typeof(String)));
                DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
                DtData.Columns.Add(new DataColumn("TolMin", typeof(String)));
                DtData.Columns.Add(new DataColumn("TolMax", typeof(String)));
                DtData.Columns.Add(new DataColumn("Classification", typeof(String)));
                DtData.Columns.Add(new DataColumn("MethodInsp", typeof(String)));
                DtData.Columns.Add(new DataColumn("P1", typeof(String)));
                DtData.Columns.Add(new DataColumn("P2", typeof(String)));
                DtData.Columns.Add(new DataColumn("P3", typeof(String)));
                DtData.Columns.Add(new DataColumn("P4", typeof(String)));
                DtData.Columns.Add(new DataColumn("P5", typeof(String)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
                DtData.Columns.Add(new DataColumn("min", typeof(String)));
                DtData.Columns.Add(new DataColumn("max", typeof(String)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                for (int i = 0; i < GrdSCInsp.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["InspNo"] = Convert.ToString(com);
                    DRow["Character"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[0].Value);
                    DRow["Specification"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[1].Value);
                    DRow["TolMin"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[2].Value);
                    DRow["TolMax"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[3].Value);
                    DRow["Classification"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[4].Value);
                    DRow["MethodInsp"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[5].Value);
                    DRow["P1"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[6].Value);
                    DRow["P2"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[7].Value);
                    DRow["P3"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[8].Value);
                    DRow["P4"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[9].Value);
                    DRow["P5"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[10].Value);
                    DRow["min"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[16].Value);
                    DRow["max"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[17].Value);
                    DRow["Remarks"] = Convert.ToString(GrdSCInsp.Rows[i].Cells[18].Value);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                DtAllocate1 = DtData1;
                DtAllocate2 = DtData2;
                DTCondAcptAllocate = DTCondAcptData;

                DataTable Dt2 = new DataTable();
                DataTable DtAllocatepara = new DataTable(); 
                DataRow DRow2 = null;
                DtAllocatepara.Rows.Clear();

                Dt2.Columns.Add("Character", typeof(String));
                Dt2.Columns.Add("Range", typeof(String));
                Dt2.Columns.Add("Parameter", typeof(String));
                Dt2.Columns.Add("Value", typeof(String));
                Dt2.Columns.Add(new DataColumn("SLNO", typeof(int)));

                if (flexparameters.Rows.Count > 1)
                {
                    for (int i = 1; i < flexparameters.Rows.Count; i++)
                    {
                        for (int j = 1; j < flexparameters.Cols.Count; j++)
                        {
                            if (Convert.ToString(flexparameters[0, j]) != "Parameters")
                            {
                                DRow = Dt2.NewRow();
                                DRow["Character"] = Convert.ToString(flexparameters[0, j]);
                                DRow["Range"] = Convert.ToString(flexparameters[1, j]);
                                DRow["Parameter"] = Convert.ToString(flexparameters[i, 1]);
                                DRow["Value"] = Convert.ToString(flexparameters[i, j]);
                                DRow["SLNO"] = Convert.ToInt32(i + 1);
                                Dt2.Rows.Add(DRow);
                                DtAllocatepara = Dt2;
                            }

                        }
                    }
                }

                int _intIncNo1 = SW.SWGetMaxCode1("Tbl_SCInspHD", "heatinc", "prodcode", TxtPartCode.Text, "Accyr", SWOT_MFG.MdlAuto.StrAccYear);

                textBox1.Text = Convert.ToString(String.Format("{0:D2}", _intIncNo1));

                DtInsert = BL.SCInspHD(com.ToString(), TxtAccYear.Text, TxtInspDt.Text, _intIncNo.ToString(), TxtGrnNo.Text, 
                    TxtGrnDt.Text, TxtSCCode.Text, TxtSCName.Text,
                TxtPartCode.Text, TxtPartName.Text, TxtJobCardNo.Text, TxtJobCardDt.Text, TxtCategory.Text, TxtUom.Text,
                TxtRecvQty.Text, TxtAccptQty.Text,
                TxtConAccQty.Text, TxtRejQty.Text, TxtRewQty.Text, TxtSampQty.Text, TxtTestCertNo.Text, TxtTestCertDt.Text,
                TxtInspBy.Text, TxtAppBy.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,
                SW.SWDateNow(), Flagtype, DtAllocate, DtAllocate1, DtAllocate2, 
                TxtLocationCode.Text, txtProcessType.Text, TxtScrab.Text, CmbType.Text,
                TxtInspQty.Text, TxtPendingGrn.Text, TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtCert4.Text, TxtCert5.Text,
                TxtSCDCNo.Text, TxtSCDCDate.Text, TxtHeatNo.Text, TxtHeatDate.Text, CboDisAssemble.Text, DTCondAcptAllocate, DtAllocatepara,CmbToolFlowProcess.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error")
                {
                 //modified by vino171024   MessageBox.Show("Inspection No" + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Inspection No : " + TxtInspNo.Text + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //{
                    //    //if (TxtEmail.Text != "")
                    //    //{
                    //        LoadReport();
                    //    //}
                    //    //else
                    //    //{
                    //    //    MessageBox.Show("Supplier" + " " + TxtSCName.Text + " " + " Has No Mail Id", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //    //}

                    //}


                    if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Subcontractor Inspection", "", "", ""))
                    {
                        if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            LoadReport();
                        }
                    }


                    SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtInspNo.ReadOnly = true;
                    PnlInspParameters.Visible = false;
                    groupBox2.Visible = true;
                    Dt2.Rows.Clear();
                    CmbJobCardType.SelectedIndex = -1;
                    flexparameters.Rows.Count = 1;
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdReject.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdSCInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    TxtInsp1.Text = MdlAuto.StrUserName;
                    ///  FillGrid();
                    CodeGen();
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    TxtLocationCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SCInsp":
                        SW.SWComSearch("select InspNo,InspDt,GRNNo,GRNDt,SCCode,SCName,ProdCode from Tbl_SCInspHD where Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "SCInsp", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "GRNNo", "GRN No", "GRNDt", "GRN Date", "SCCode", "SubContractor Code", "SCName", "SubContractor Name", "ProdCode", "Prod No", "", 0, "");
                        break;

                    case "GRNInsp":
                        //SW.SWComSearch("select DISTINCT SCGrnNo,ProcessType,SubContCode,SubContName,RetItemCode,RetItemName,JobCardNo from ViwSCInspPnd where LocationCode='" + TxtLocationCode.Text + "' ", "GRNInsp", "SCGrnNo", "ProcessType", this, "where", "GRN No", "Process Type", "Desc", "SubContCode", "SubContractor Code", "SubContName", "SubContractor Name", "RetItemCode", "Part No", "RetItemName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");
                        SW.SWComSearch("select DISTINCT SCGrnNo,ProcessType,SubContCode,SubContName,RetItemCode,RetItemName,JobCardNo from ViwSCInspPnd where LocationCode='" + TxtLocationCode.Text + "' and SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) ", "GRNInsp", "SCGrnNo", "ProcessType", this, "where", "GRN No", "Process Type", "Desc", "SubContCode", "SubContractor Code", "SubContName", "SubContractor Name", "RetItemCode", "Part No", "RetItemName", "Part Name", "JobCardNo", "JobCard No", "", 0, "");

                        break;

                    case "SCInspRej":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "SCInspRej", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "OpcodeRej":
                        SW.SWComSearch(" select Distinct c.operationcode,c.operationname  from tbl_operation c ", "OpcodeRej", "c.OperationCode", "c.OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SCInspVendorRW":
                      
                            SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c ", "SCInspVendorRW", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        break;
                    case "VendorCodeRej":
                        if (Convert.ToString(GrdReject.CurrentRow.Cells[3].Value) == "Material Scrap")
                        {
                            SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c where c.PartyType in ('Supplier' ,'Both')", "VendorCodeRej", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select c.PartyCode,c.PartyName from Tbl_vendorhd c where c.PartyType in ('SubContractor' ,'Both')", "VendorCodeRej", "c.PartyCode", "c.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SCInspOPcode":
                        String ToolOp = "";
                        ToolOp = SW.SWGet_Name("Type", "Tbl_SCDCToolProcess", "Type", "Yes");
                        if(ToolOp == "")
                        {
                        SW.SWComSearch("select  c.operationcode,c.operationname  from Tbl_FlowProcessDt as a,(select Distinct *  from Tbl_FlowProcessDt where  RetItemCode ='" + TxtPartCode.Text + "') as b , tbl_operation as c where c.operationcode=a.opcode and  a.OpNo <= b.opno  and b.itemcode=a.itemcode ", "SCInspOPcode", "c.OperationCode", "c.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch(" select   Distinct  c.operationcode,c.operationname  from T002_ToolFlowProcessDt as a,tbl_operation as c where c.operationcode=a.OperationCode and a.InternalWoNo<>'' and a.ItemCode='" + TxtPartCode.Text + "' ", "SCInspOPcode", "c.OperationCode", "c.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                            //  SW.SWComSearch(" select distinct a.OperationCode,a.OperationName  from Tbl_SCDcOp as a,Tbl_SCGrndc as b where a.DesMemoNo=b.DcNo and b.SCGrnNo='" + TxtGrnNo.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "' ", "SCInspOPcode", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SCInspRW":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "SCInspRW", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InsBy":
                        SW.SWComSearch("select DISTINCT EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "InsBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "AppBy":
                        SW.SWComSearch("select DISTINCT EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "AppBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        /// SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "selectGroup":
                        if (TxtsItemName.Text == "")
                        {
                            SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwSCInspPnd a,ViwItemDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.RetItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName  from ViwSCInspPnd a,ViwItemAllDetails b,Tbl_MainGroup c where a.LocationCode='" + TxtLocationCode.Text + "' and a.RetItemCode ='" + TxtSItemCode.Text + "' and a.RetItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "selectGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "selectItem":
                        if (TxtGrpName.Text == "")
                        {
                            SW.SWComSearch("select  a.RetItemCode,b.CustomerPartno,a.RetItemName from ViwSCInspPnd a, ViwItemAllDetails b where a.RetItemCode=b.itemcode  and a.LocationCode='" + TxtLocationCode.Text + "' ", "selectItem", "a.RetItemCode", "b.CustomerPartno", this, "where", "Item Code", "Customer Part No", "Asc", "a.RetItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.RetItemCode,b.CustomerPartno,a.RetItemName  from ViwSCInspPnd a,ViwItemAllDetails b where a.RetItemCode=b.itemcode  and a.LocationCode='" + TxtLocationCode.Text + "' and b.MainGroup ='" + TxtGrpCode.Text + "' and a.RetItemCode=b.ItemCode", "selectItem", "a.RetItemCode", "b.CustomerPartno", this, "where", "Item Code", "Customer Part No", "Asc", "a.RetItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "INSPNO":
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a where a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");

                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where  a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a where  A.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.SCName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }



                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "c.PartyName", "a.SCName", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where  a.ProdName='" + txtItem1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }


                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where  a.ProdName='" + txtItem1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }

                        if ((txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.LocationCode='" + txtLocation1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }
                        if ((txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.InspNo,a.InspDt,A.SCCode,a.SCName,A.GRNNo,A.ProdCode,a.ProdName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "INSPNO", "a.InspNo", "a.InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.SCCode", "Party Code", "a.SCName", "Party Name", "a.GRNNo", "GRN No", "a.ProdCode", "Item Code", "a.ProdName", "Item Name", "", 0, "");
                        }


                        break;



                    case "Item1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }



                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  where a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.SCName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "'  and  a.SCName='" + txtSupplier1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and  a.SCName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.ProdCode,a.ProdName,b.CustomerPartNo from Tbl_SCInspHD a, Tbl_ItemHd B where a.ProdCode=B.ItemCode and   a.InspNo='" + TxtInsp1.Text + "' and  A.SCName='" + txtSupplier1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Item1", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "Supplier1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where  a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where a.InspNo='" + TxtInsp1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a where  a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where  a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "' and a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.GRNNo='" + txtGrn1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.LocationCode='" + txtLocation1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct A.SCCode,a.SCName from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'and  a.LocationCode='" + txtLocation1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Supplier1", "a.SCCode", "a.SCName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;




                    case "Grn1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a where    a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where  a.InspNo='" + TxtInsp1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where  a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where    a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "' and a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where  a.InspNo='" + TxtInsp1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a where  a.ProdName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where  a.LocationCode='" + txtLocation1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a where   a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.LocationCode='" + txtLocation1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.InspNo='" + TxtInsp1.Text + "'  and  a.LocationCode='" + txtLocation1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where   a.LocationCode='" + txtLocation1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtLocation1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_SCInspHD a  where  a.InspNo='" + TxtInsp1.Text + "' and  a.LocationCode='" + txtLocation1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;
                    case "Location1":

                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a, Tbl_Location d where a.LocationCode=d.LocationCode and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");

                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a, Tbl_Location d where a.LocationCode=d.LocationCode  and a.InspNo='" + TxtInsp1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a, Tbl_Location d where a.LocationCode=d.LocationCode and a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a,Tbl_Location d where a.LocationCode=d.LocationCode and  a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            //SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from TBL_SUPPINSPHD a ,tbl_Itemhd b,Tbl_VendorHd c where a.ItemCode=b.ItemCode and a.SuppCode=c.PartyCode and c.PartyName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No ", "GRN Date", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a , Tbl_Location d where a.LocationCode=d.LocationCode  and  a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode and   a.InspNo='" + TxtInsp1.Text + "' and a.ProdName='" + txtItem1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }

                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.InspNo='" + TxtInsp1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.InspNo='" + TxtInsp1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "d.LocationName", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode and  a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.GRNNo='" + txtGrn1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }


                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a , Tbl_Location d where a.LocationCode=d.LocationCode  and  a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text == "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.InspNo='" + TxtInsp1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.GRNNo='" + txtGrn1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text == "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode  and  a.InspNo='" + TxtInsp1.Text + "'  and  a.GRNNo='" + txtGrn1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text == "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode and  a.GRNNo='" + txtGrn1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        if ((TxtInsp1.Text != "Press F1 For Help") && (txtItem1.Text != "Press F1 For Help") && (txtSupplier1.Text != "Press F1 For Help") && (txtGrn1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select distinct a.LocationCode,d.LocationName from Tbl_SCInspHD a ,Tbl_Location d where a.LocationCode=d.LocationCode and   a.InspNo='" + TxtInsp1.Text + "' and  a.GRNNo='" + txtGrn1.Text + "'  and  a.ProdName='" + txtItem1.Text + "' and a.SCName='" + txtSupplier1.Text + "'  and a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.InspDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "d.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", " ", "", " ", "", 0, "");
                        }
                        break;

                    case "CondAcptREASON":
                        SW.SWComSearch("select ReasonCode,ReasonName from TBL_REASON where ReasonType='Quality'", "CondAcptREASON", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "INSPNO":
                        TxtInsp1.Text = Convert.ToString(FrmView.listvar);
                        break;

                    case "Location1":
                        txtLocation1.Text = FrmView.listvar;
                        break;

                    case "Grn1":
                        txtGrn1.Text = FrmView.listvar;
                        break;

                    case "Supplier1":
                        txtSupplier1.Text = FrmView.ListSubVar;
                        break;
                    case "Item1":
                        txtItem1.Text = FrmView.ListSubVar;
                        break;


                    case "SCInspVendorRW":

                        if (SW.SWGridCheckReapted(GrdRework, FrmView.listvar, 6))
                        {

                            int RowCountRwVen = GrdRework.RowCount;
                            GrdRework.Rows[RowCountRwVen - 2].Cells[6].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "VendorCodeRej":

                        if (SW.SWGridCheckReapted(GrdReject, FrmView.listvar, 6))
                        {

                           int RowCount1 = GrdReject.RowCount;
                            GrdReject.Rows[RowCount1 - 2].Cells[6].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This Vendor Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "OpcodeRej":

                        string strReasonCode1 = "";
                        if (GrdReject.CurrentRow.Cells[0].Value == null)
                        {
                            strReasonCode1 = "";
                        }
                        else
                        {
                            strReasonCode1 = GrdReject.CurrentRow.Cells[0].Value.ToString();
                        }


                        if (SW.SWGridCheckReaptedTwo(GrdReject, FrmView.listvar, strReasonCode1, 4, 0))
                        {
                            // GrdRej.Rows.Add();
                            int RowCountoprej = GrdReject.RowCount;
                            GrdReject.Rows[RowCountoprej - 2].Cells[4].Value = FrmView.listvar;
                            GrdReject.Rows[RowCountoprej - 2].Cells[5].Value = FrmView.ListSubVar;
                           
                        }
                        else
                        {
                            MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "GRNInsp":



                        if (Check(FrmView.listvar) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable Dt = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Subcontractor Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", FrmView.listvar);
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == false)
                                {
                                    MessageBox.Show("This GRN No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                                    return;
                                }
                                else
                                {
                                    TxtRejQty.Clear();
                                    TxtPendingGrn.Clear();
                                    TxtInspQty.Clear();
                                    TxtGrnNo.Text = FrmView.listvar;
                                    txtProcessType.Text = FrmView.ListSubVar;
                                    TxtGrnDt.Text = Convert.ToDateTime(SW.SWGet_Name("ScGrnDate", "Tbl_SCGrnHd", "ScGrnNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                                    TxtSCCode.Text = FrmView.ListSubVar1;
                                    TxtSCName.Text = FrmView.ListSubVar2;
                                    TxtPartCode.Text = FrmView.ListSubVar3;
                                    TxtPartName.Text = FrmView.ListSubVar4;
                                    TxtJobCardNo.Text = FrmView.ListSubVar5;
                                    string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "ScGrnNo", FrmView.listvar);
                                    String Time = "";
                                    if (Entrydate != "")
                                    {
                                        Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                                    }
                                    else
                                    {
                                        string Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_ProductionGrnHd", "ProductionGrnNo", TxtGrnNo.Text);
                                        Time = Convert.ToDateTime(Entrydate1).ToString("hh:mm tt");
                                    }
                                    if (Time == "12:00 AM")
                                    {
                                        TxtGrnTime.Text = "";
                                    }
                                    else
                                    {
                                        TxtGrnTime.Text = Time;
                                    }
                                    if ((FrmView.ListSubVar5 == ""))
                                    {
                                        TxtJobCardDt.Text = "";
                                    }
                                    else
                                    {

                                        TxtJobCardDt.Text = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");
                                    }
                                    TxtUom.Text = SW.SWGetTblFld("UOM", "ViwItemDetails ", "ItemCode", FrmView.ListSubVar3, "", "", "", "");
                                    TxtRecvQty.Text = SW.SWGetTblFld("RecQuantity", "Tbl_SCGrnDt", "SCGrnNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar5, "RetItemCode", FrmView.ListSubVar3);
                                    TxtPendingGrn.Text = SW.SWGetTblFld("PndQty", "ViwSCInspPnd", "SCGrnNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar5, "RetItemCode", FrmView.ListSubVar3);

                                    txtProcessType.Text = SW.SWGet_NameThree("ProcessType", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "JobCardNo", TxtJobCardNo.Text, "RetItemCode", TxtPartCode.Text);


                                    // CmbJobCardType.Text = SW.SWGet_Name("GRNType", "Tbl_SCGrnHd", "SCGrnNo", TxtGrnNo.Text);
                                    TxtCategory.Text = SW.SWGetTblFld("Category", "ViwItemDetails ", "ItemCode", FrmView.ListSubVar3, "", "", "", "");
                                    DisplayPartSpec(FrmView.ListSubVar3);
                                    TxtInspQty.Focus();

                                }

                            }

                            else
                            {

                                MessageBox.Show("This GRN No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                                return;
                            }
                        }

                        else
                        {


                            TxtRejQty.Clear();
                            TxtPendingGrn.Clear();
                            TxtInspQty.Clear();
                            TxtGrnNo.Text = FrmView.listvar;
                            txtProcessType.Text = FrmView.ListSubVar;
                            TxtGrnDt.Text = Convert.ToDateTime(SW.SWGet_Name("ScGrnDate", "Tbl_SCGrnHd", "ScGrnNo", FrmView.listvar)).ToString("dd/MM/yyyy");
                            TxtSCCode.Text = FrmView.ListSubVar1;
                            TxtSCName.Text = FrmView.ListSubVar2;
                            TxtPartCode.Text = FrmView.ListSubVar3;
                            TxtPartName.Text = FrmView.ListSubVar4;
                            TxtJobCardNo.Text = FrmView.ListSubVar5;
                            string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "ScGrnNo", FrmView.listvar);
                            String Time = "";
                            if (Entrydate != "")
                            {
                                Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                            }
                            else
                            {
                                string Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_ProductionGrnHd", "ProductionGrnNo", TxtGrnNo.Text);
                                Time = Convert.ToDateTime(Entrydate1).ToString("hh:mm tt");
                            }
                            if (Time == "12:00 AM")
                            {
                                TxtGrnTime.Text = "";
                            }
                            else
                            {
                                TxtGrnTime.Text = Time;
                            }
                            if ((FrmView.ListSubVar5 == ""))
                            {
                                TxtJobCardDt.Text = "";
                            }
                            else
                            {

                                TxtJobCardDt.Text = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");
                            }
                            TxtUom.Text = SW.SWGetTblFld("UOM", "ViwItemDetails ", "ItemCode", FrmView.ListSubVar3, "", "", "", "");
                            TxtRecvQty.Text = SW.SWGetTblFld("RecQuantity", "Tbl_SCGrnDt", "SCGrnNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar5, "RetItemCode", FrmView.ListSubVar3);
                            TxtPendingGrn.Text = SW.SWGetTblFld("PndQty", "ViwSCInspPnd", "SCGrnNo", FrmView.listvar, "JobCardNo", FrmView.ListSubVar5, "RetItemCode", FrmView.ListSubVar3);
                            txtProcessType.Text = SW.SWGet_NameThree("ProcessType", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "JobCardNo", TxtJobCardNo.Text, "RetItemCode", TxtPartCode.Text);
                            TxtCategory.Text = SW.SWGetTblFld("Category", "ViwItemDetails ", "ItemCode", FrmView.ListSubVar3, "", "", "", "");
                            DisplayPartSpec(FrmView.ListSubVar3);
                            TxtInspQty.Focus();

                        }
                        break;

                    case "SCInspRej":
                        int RowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdReject, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdReject.Rows.Add();
                            RowCount = GrdReject.RowCount;
                            GrdReject.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdReject.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdReject.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdReject.CurrentCell = GrdReject.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "SCInspOPcode":

                             string strReasonCode = "";
                            if (GrdRework.CurrentRow.Cells[2].Value == null)
                            {
                                strReasonCode = "";
                            }
                            else
                            {
                                strReasonCode = GrdRework.CurrentRow.Cells[2].Value.ToString();
                            }

                            if (SW.SWGridCheckReaptedTwo(GrdRework, FrmView.listvar, strReasonCode, 0, 2))
                            {
                                GrdRework.Rows.Add();
                                RowCount = GrdRework.RowCount;
                                GrdRework.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                                GrdRework.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                                GrdRework.Rows[RowCount - 2].Cells[2].Selected = true;
                                GrdRework.CurrentCell = GrdRework.Rows[RowCount - 2].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code Already Exist", SW.strCompanyName);
                            }
                           
                        
                        break;


                    case "SCInspRW":

                         string strOperationCode = "";
                        if (GrdRework.CurrentRow.Cells[0].Value == null)
                        {
                            strOperationCode = "";
                        }
                        else
                        {
                            strOperationCode = GrdRework.CurrentRow.Cells[0].Value.ToString();
                        }
                            if (SW.SWGridCheckReaptedTwo(GrdRework, strOperationCode, FrmView.listvar, 0, 2))
                        {

                            RowCount = GrdRework.RowCount;
                            GrdRework.Rows[RowCount - 2].Cells[2].Value = FrmView.listvar;
                            GrdRework.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar;
                            GrdRework.Rows[RowCount - 2].Cells[4].Selected = true;
                            GrdRework.CurrentCell = GrdRework.Rows[RowCount - 2].Cells[4];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                   
                        break;

                    case "InsBy":
                        TxtInspBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "AppBy":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtRemarks.Focus();
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtGrnNo.Focus();
                        break;
                    case "CondAcptREASON":
                        int RowCount2;
                        if (SW.SWGridCheckReaptedTwo(GrdCondReason, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdCondReason.Rows.Add();
                            RowCount2 = GrdCondReason.RowCount;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[0].Value = FrmView.listvar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdCondReason.Rows[RowCount2 - 2].Cells[2].Selected = true;
                            GrdCondReason.CurrentCell = GrdCondReason.Rows[RowCount2 - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Reason Code Already Exist", SW.strCompanyName);
                        }
                        break;
                    case "selectGroup":
                        TxtGrpCode.Text = FrmView.listvar;
                        TxtGrpName.Text = FrmView.ListSubVar;

                        break;



                    case "selectItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtsItemName.Text = FrmView.ListSubVar;

                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void DisplayPartSpec(String PartCode)
        //{
        //    try
        //    {
        //        //if (TxtCategory.Text == "PA")
        //        //{
        //        SqlConnection con;
        //        con = SW.SwotConnection();
        //        DataSet ds = new DataSet();
        //        SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_ItemSpecification where ItemCode='" + PartCode + "' order by SINO", con);
        //        sda.Fill(ds, "Tbl_ItemSpecification");
        //        int row = ds.Tables[0].Rows.Count;
        //        GrdSCInsp.Rows.Clear();
        //        for (int i = 0; i < row; i++)
        //        {
        //            GrdSCInsp.Rows.Add();
        //            GrdSCInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
        //            GrdSCInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
        //            GrdSCInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
        //            GrdSCInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["ToleranceMax"].ToString();
        //            GrdSCInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Criticality"].ToString();
        //            GrdSCInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
        //            GrdSCInsp.Rows[i].Cells[0].ReadOnly = true;
        //            GrdSCInsp.Rows[i].Cells[1].ReadOnly = true;
        //            GrdSCInsp.Rows[i].Cells[2].ReadOnly = true;
        //            GrdSCInsp.Rows[i].Cells[3].ReadOnly = true;
        //            GrdSCInsp.Rows[i].Cells[4].ReadOnly = true;
        //            GrdSCInsp.Rows[i].Cells[5].ReadOnly = true;
        //        }
        //        //}

        //        //else if (TxtCategory.Text == "SF")
        //        //{
        //        //    SqlConnection con;
        //        //    con = SW.SwotConnection();
        //        //    DataSet ds = new DataSet();
        //        //    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where RetItemCode='" + PartCode + "' order by SINo", con);
        //        //    sda.Fill(ds, "Tbl_FlowProcessInner");
        //        //    int row = ds.Tables[0].Rows.Count;
        //        //    GrdSCInsp.Rows.Clear();
        //        //    for (int i = 0; i < row; i++)
        //        //    {
        //        //        GrdSCInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
        //        //        GrdSCInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
        //        //        GrdSCInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TMinSign"].ToString() + ds.Tables[0].Rows[i]["TolMinimum"].ToString();
        //        //        GrdSCInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TMaxSign"].ToString() + ds.Tables[0].Rows[i]["TolMaximum"].ToString();
        //        //        GrdSCInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
        //        //        GrdSCInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
        //        //    }
        //        //}
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        public void DisplayPartSpec(String PartCode)
        {
            try
            {
                string Status = SW.SWGet_Name("Status", "Tbl_FlowProcessDt", "RetItemCode", PartCode);
                if (Status == "Finished")
                {
                    //String Inprocess = SW.SWGet_Name("InprocessInspection", "Tbl_FlowProcessDt", "RetItemCode", PartCode);
                    //if (Inprocess == "0")
                    //{
                    //    SqlConnection con;
                    //    con = SW.SwotConnection();
                    //    DataSet ds = new DataSet();
                    //    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_ItemSpecification where  ItemCode='" + PartCode + "' order by SINO", con);
                    //    sda.Fill(ds, "Tbl_ItemSpecification");
                    //    int row = ds.Tables[0].Rows.Count;
                    //    GrdSCInsp.Rows.Clear();
                    //    for (int i = 0; i < row; i++)
                    //    {
                    //        GrdSCInsp.Rows.Add();
                    //        GrdSCInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characterstics"].ToString();
                    //        GrdSCInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                    //        GrdSCInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["Tolerancemin"].ToString();
                    //        GrdSCInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["ToleranceMax"].ToString();
                    //        GrdSCInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Criticality"].ToString();
                    //        GrdSCInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethodCheck"].ToString();
                    //    }
                    //}
                    //else
                    //{
                        SqlConnection con;
                        con = SW.SwotConnection();
                        DataSet ds = new DataSet();
                        SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where RetItemCode='" + PartCode + "' order by SINo", con);
                        sda.Fill(ds, "Tbl_FlowProcessInner");
                        int row = ds.Tables[0].Rows.Count;
                        GrdSCInsp.Rows.Clear();
                        for (int i = 0; i < row; i++)
                        {
                            GrdSCInsp.Rows.Add();
                            GrdSCInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characters"].ToString();
                            GrdSCInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                            GrdSCInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TolMinimum"].ToString();
                            GrdSCInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TolMaximum"].ToString();
                            GrdSCInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                            GrdSCInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethOfCheck"].ToString();
                        }
                    }
                //}
                else if (TxtCategory.Text == "SemiFinished")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                    SqlDataAdapter sda = new SqlDataAdapter("select * from Tbl_FlowProcessInner where RetItemCode='" + PartCode + "' order by SINo", con);
                    sda.Fill(ds, "Tbl_FlowProcessInner");
                    int row = ds.Tables[0].Rows.Count;
                    GrdSCInsp.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdSCInsp.Rows.Add();
                        GrdSCInsp.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["Characters"].ToString();
                        GrdSCInsp.Rows[i].Cells[1].Value = ds.Tables[0].Rows[i]["Specification"].ToString();
                        GrdSCInsp.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["TolMinimum"].ToString();
                        GrdSCInsp.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["TolMaximum"].ToString();
                        GrdSCInsp.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Classification"].ToString();
                        GrdSCInsp.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["MethOfCheck"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String Flagtype)
        {
            try
            {
                DataTable dt = new DataTable();
                String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                dt = BL.Inspselect("SelectDt", com, "", "", "", "", "", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCInsp.Rows.Add();
                        GrdSCInsp.Rows[i].Cells[0].Value = dt.Rows[i]["Character"].ToString();
                        GrdSCInsp.Rows[i].Cells[1].Value = dt.Rows[i]["Specification"].ToString();
                        GrdSCInsp.Rows[i].Cells[2].Value = dt.Rows[i]["TolMin"].ToString();
                        GrdSCInsp.Rows[i].Cells[3].Value = dt.Rows[i]["TolMax"].ToString();
                        GrdSCInsp.Rows[i].Cells[4].Value = dt.Rows[i]["Classification"].ToString();
                        GrdSCInsp.Rows[i].Cells[5].Value = dt.Rows[i]["MethodInsp"].ToString();
                        GrdSCInsp.Rows[i].Cells[6].Value = dt.Rows[i]["P1"].ToString();
                        GrdSCInsp.Rows[i].Cells[7].Value = dt.Rows[i]["P2"].ToString();
                        GrdSCInsp.Rows[i].Cells[8].Value = dt.Rows[i]["P3"].ToString();
                        GrdSCInsp.Rows[i].Cells[9].Value = dt.Rows[i]["P4"].ToString();
                        GrdSCInsp.Rows[i].Cells[10].Value = dt.Rows[i]["P5"].ToString();
                        GrdSCInsp.Rows[i].Cells[16].Value = dt.Rows[i]["min"].ToString();
                        GrdSCInsp.Rows[i].Cells[17].Value = dt.Rows[i]["max"].ToString();
                        GrdSCInsp.Rows[i].Cells[18].Value = dt.Rows[i]["Remarks"].ToString();
                        if (SW.ChkRepeatDataThree("Tbl_ItemSpecification", "Characterstics", dt.Rows[i]["Character"].ToString(),
                            "Specification", dt.Rows[i]["Specification"].ToString(), "ItemCode", TxtPartCode.Text) == false)
                        {
                            GrdSCInsp.Rows[i].Cells[0].ReadOnly = true;
                            GrdSCInsp.Rows[i].Cells[1].ReadOnly = true;
                            GrdSCInsp.Rows[i].Cells[2].ReadOnly = true;
                            GrdSCInsp.Rows[i].Cells[3].ReadOnly = true;
                            GrdSCInsp.Rows[i].Cells[4].ReadOnly = true;
                            GrdSCInsp.Rows[i].Cells[5].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDynamicPara(String Type, String InspNo)
        {
            try
            {
               
                DataSet DS = new DataSet();
                DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                int row1 = DS.Tables[0].Rows.Count;
                if (row1 > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                    {

                        PnlInspParameters.Visible = true;
                        groupBox2.Visible = false;

                        DataTable InspParam = new DataTable();
                        //TxtRecvQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                        //Double QQty = 0;

                        DataTable Ins1 = new DataTable();
                        DataTable Ins2 = new DataTable();
                        Ins1 = BL.Inspselect("Selectparameter", InspNo, "", "", "", "", "", "", "", "", "", "", "");
                        Ins2 = BL.Inspselect("SelectPARAChara", InspNo, "", "", "", "", "", "", "", "", "", "", "");
                        InspParam = BL.Inspselect("SelectPARA", InspNo, "", "", "", "", "", "", "", "", "", "", "");

                        flexparameters.Rows.Count = 2;
                        flexparameters.Rows.Fixed = 2;
                        flexparameters.Cols.Count = 0;
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                        if (Ins2.Rows.Count > 0)
                        {
                            for (int i = 0; i < Ins2.Rows.Count; i++)
                            {
                                flexparameters.Cols.Count += 1;
                                if (Ins2.Rows[i]["Character"].ToString() != "Parameters")
                                {

                                    flexparameters[0, flexparameters.Cols.Count - 1] = Ins2.Rows[i]["Character"].ToString();
                                    flexparameters[1, flexparameters.Cols.Count - 1] = Ins2.Rows[i]["Range"].ToString();
                                }
                                //flexparameters[flexparameters.Rows.Count - 1, 1] = InspParam.Rows[i]["Parameters"].ToString();
                               // flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Range"].ToString();
                            }
                        }
                        for (int i = 0; i < Ins1.Rows.Count; i++)
                        {
                            flexparameters.Rows.Count += 1;
                            if (InspParam.Rows[i]["Parameter"].ToString() != "")
                            {
                                flexparameters[flexparameters.Rows.Count - 1, 1] = Ins1.Rows[i]["Parameter"].ToString();

                                for (int j = 2; j < flexparameters.Cols.Count; j++)
                                {
                                    var Results = from row in InspParam.AsEnumerable()
                                                  where
                                                      ((row.Field<String>("Parameter") == Convert.ToString(Ins1.Rows[i]["Parameter"]))
                                                      && (row.Field<string>("Character") == Convert.ToString(flexparameters[0, j])))
                                                  select row;
                                    DataTable DTVocuher = new DataTable();
                                    if (Results.Any())
                                    {
                                        DTVocuher = Results.CopyToDataTable();
                                    }
                                    if (DTVocuher.Rows.Count > 0)
                                    {
                                        flexparameters[flexparameters.Rows.Count - 1, j] = Convert.ToString(DTVocuher.Rows[0]["Value"]);
                                    }
                                }
                            }

                        }
                        //for (int i = 0; i < flexparameters.Rows.Count; i++)
                        //{
                        //    for (int j = 2; j < flexparameters.Cols.Count; j++)
                        //    {
                        //        var Results = from row in InspParam.AsEnumerable()
                        //                      where
                        //                          ((row.Field<String>("Parameter") == Convert.ToString(flexparameters[i, 1])) 
                        //                          && (row.Field<string>("Character") == Convert.ToString(flexparameters[i, j])))
                        //                      select row;
                        //        DataTable DTVocuher = new DataTable();
                        //        if (Results.Any())
                        //        {
                        //            DTVocuher = Results.CopyToDataTable();
                        //        }
                        //        if (DTVocuher.Rows.Count > 0)
                        //        {
                        //            flexparameters[i, j] = Convert.ToString(DTVocuher.Rows[0]["Value"]);
                        //        }
                        //    }

                        //}

                        
                        SW.SWRowHeaderNocomp(flexparameters);

                    }

                    else
                    {
                        PnlInspParameters.Visible = false;
                        groupBox2.Visible = true;

                    }
                }
                else
                {
                    PnlInspParameters.Visible = false;
                    groupBox2.Visible = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        public void DisplayHeaderTable(String InspNo)
        {
            try
            {
                DataTable DT = new DataTable();
                string Time = "";
                DT = BL.Inspselect("SelectHD", InspNo, "", "", "", "", "", "", "", "", "", "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    TxtInspDt.Text = (Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy"));
                    TxtGrnNo.Text = DT.Rows[0]["GRNNo"].ToString();
                    if ((DT.Rows[0]["GRNDt"].ToString() == ""))
                    {
                        TxtGrnDt.Text = "";
                    }
                    else
                    {
                        TxtGrnDt.Text = (Convert.ToDateTime(DT.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSCCode.Text = DT.Rows[0]["SCCode"].ToString();
                    TxtSCName.Text = DT.Rows[0]["SCName"].ToString();
                    TxtPartCode.Text = DT.Rows[0]["ProdCode"].ToString();
                    txtCustPart.Text = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DT.Rows[0]["ProdCode"].ToString());
                    TxtPartName.Text = DT.Rows[0]["ProdName"].ToString();
                    TxtJobCardNo.Text = DT.Rows[0]["JobCardNo"].ToString();
                    if ((DT.Rows[0]["JobCardDate"].ToString() == ""))
                    {
                        TxtJobCardDt.Text = "";
                    }
                    else
                    {
                        TxtJobCardDt.Text = Convert.ToDateTime(DT.Rows[0]["JobCardDate"]).ToString("dd/MM/yyyy");
                    }
                    string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "ScGrnNo", TxtGrnNo.Text);
                    if (Entrydate != "")
                    {
                        Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                    }
                    else
                    {
                        string Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_ProductionGrnHd", "ProductionGrnNo", TxtGrnNo.Text);
                        Time = Convert.ToDateTime(Entrydate1).ToString("hh:mm tt");
                    }
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }
                    TxtCategory.Text = DT.Rows[0]["Category"].ToString();
                    TxtUom.Text = DT.Rows[0]["UOM"].ToString();
                    TxtInspQty.Text = DT.Rows[0]["InpectionQty"].ToString();
                    TxtPendingGrn.Text = DT.Rows[0]["PendingQty"].ToString();
                    TxtRecvQty.Text = DT.Rows[0]["RecvQty"].ToString();
                    TxtAccptQty.Text = DT.Rows[0]["AccptQty"].ToString();
                    TxtConAccQty.Text = DT.Rows[0]["CondAccQty"].ToString();
                    TxtRejQty.Text = DT.Rows[0]["RejctQty"].ToString();
                    TxtRewQty.Text = DT.Rows[0]["ReworkQty"].ToString();
                    TxtSampQty.Text = DT.Rows[0]["SampleQty"].ToString();
                    TxtTestCertNo.Text = DT.Rows[0]["TestCertNo"].ToString();
                    if ((DT.Rows[0]["TestCertDate"].ToString() == ""))
                    {
                        TxtTestCertDt.Text = "";
                    }
                    else
                    {
                        TxtTestCertDt.Text = Convert.ToDateTime(DT.Rows[0]["TestCertDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtInspBy.Text = DT.Rows[0]["InspBy"].ToString();
                    TxtAppBy.Text = DT.Rows[0]["AccptBy"].ToString();
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DT.Rows[0]["LocationCode"].ToString());
                    txtProcessType.Text = DT.Rows[0]["JobCardType"].ToString();


                    TxtSCDCNo.Text = DT.Rows[0]["SCDcNo"].ToString();
                    TxtSCDCDate.Text = DT.Rows[0]["SCDcDate"].ToString();
                    // CmbJobCardType.Text = DT.Rows[0]["JobCardType"].ToString();
                    TxtScrab.Text = DT.Rows[0]["ScrabQty"].ToString();
                    CmbType.Text = DT.Rows[0]["InspType"].ToString();
                    if (DT.Rows[0]["CertNo1"].ToString() == "")
                    {
                        TxtCert1.Text = "";
                    }
                    else
                    {
                        TxtCert1.Text = DT.Rows[0]["CertNo1"].ToString();
                    }
                    if (DT.Rows[0]["CertNo2"].ToString() == "")
                    {
                        TxtCert2.Text = "";
                    }
                    else
                    {
                        TxtCert2.Text = DT.Rows[0]["CertNo2"].ToString();
                    }
                    if (DT.Rows[0]["CertNo3"].ToString() == "")
                    {
                        TxtCert3.Text = "";
                    }
                    else
                    {
                        TxtCert3.Text = DT.Rows[0]["CertNo3"].ToString();
                    }
                    if (DT.Rows[0]["CertNo4"].ToString() == "")
                    {
                        TxtCert4.Text = "";
                    }
                    else
                    {
                        TxtCert4.Text = DT.Rows[0]["CertNo4"].ToString();
                    }
                    if (DT.Rows[0]["CertNo5"].ToString() == "")
                    {
                        TxtCert5.Text = "";
                    }
                    else
                    {
                        TxtCert5.Text = DT.Rows[0]["CertNo5"].ToString();
                    }
                    TxtHeatNo.Text = DT.Rows[0]["HeatNo"].ToString();
                    if ((DT.Rows[0]["HeatDate"].ToString() == ""))
                    {
                        TxtHeatDate.Text = "";
                    }
                    else
                    {
                        TxtHeatDate.Text = (Convert.ToDateTime(DT.Rows[0]["HeatDate"]).ToString("dd/MM/yyyy"));
                    }
                    CboDisAssemble.Text= DT.Rows[0]["Disassemble"].ToString();
                    CmbToolFlowProcess.Text = DT.Rows[0]["ToolFWP"].ToString();
                    
                    

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayReworkTable(String Flagtype, String InspNo)
        {
            try
            {
                DtData1 = BL.Inspselect(Flagtype, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayRejTable(String Flagtype, String InspNo)
        {
            try
            {
                DtData2 = BL.Inspselect(Flagtype, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            try
            {
                if (Status == "Disable")
                {
                    foreach (Control ReadOblyFl in this.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = false;
                    }
                }
                else if (Status == "Enable")
                {
                    foreach (Control ReadOblyFl in this.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = true;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRework, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRework.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("SCInspOPcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdRework.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("SCInspRW");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdRework.CurrentCell.ColumnIndex == 6)
                    {
                        if (Convert.ToString(GrdRework.CurrentRow.Cells[5].Value) == "Subcontractor")
                        {
                            Callsearch("SCInspVendorRW");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                            FrmV.Show(this);
                        }
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                    if ((int)e.KeyCode == (int)Keys.F2)
                    {
                        String ResonCode;
                        ResonCode = Convert.ToString(GrdRework.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GrdRework);
                        InnerDataDelF2Rw(DtData1, ResonCode);
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdRework.Rows.Insert(GrdRework.CurrentRow.Index, DataGrid);
                    }
                
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReject_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReject, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReject.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("SCInspRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    else if (GrdReject.CurrentCell.ColumnIndex == 4)
                    {
                        if (Convert.ToString(GrdReject.CurrentRow.Cells[3].Value) == "Process Scrap")
                        {
                            Callsearch("OpcodeRej");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                            FrmV.Show(this);
                        }
                    }
                    else if (GrdReject.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("VendorCodeRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdReject.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdReject);
                    InnerDataDelF2Rej(DtData2, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdReject.Rows.Insert(GrdReject.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdReject);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("SCInspOPcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else if (GrdRework.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("SCInspRW");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else if (GrdRework.CurrentCell.ColumnIndex == 6)
                {
                    if (Convert.ToString(GrdRework.CurrentRow.Cells[5].Value) == "Subcontractor")
                    {
                        Callsearch("SCInspVendorRW");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdReject_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReject.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("SCInspRej");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else if (GrdReject.CurrentCell.ColumnIndex == 4)
                {
                    if (Convert.ToString(GrdReject.CurrentRow.Cells[3].Value) == "Process Scrap")
                    {
                        Callsearch("OpcodeRej");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                }
                else if (GrdReject.CurrentCell.ColumnIndex == 6)
                {
                    Callsearch("VendorCodeRej");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnRework_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtRewQty.Text) > 0)
                {
                    PnlCondAcptQty.Visible = false;
                    GrdSCInsp.Visible = false;
                    GrbRework.ForeColor = Color.Black;
                    GrbRework.Visible = true;
                    BtnRej.Visible = false;
                    GrbRej.Visible = false;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;
                    //GrbRework.Width = 1000;
                    //GrbRework.Height = 350;
                    //GrbRework.Left = (this.Width / 2) - (GrbRework.Width / 2);
                    //GrbRework.Top = (this.Height / 3) - (GrbRework.Height / 3);
                    TxtInnRewQty.Text = TxtRewQty.Text;
                    TxtRwInspNo.Text = TxtInspNo.Text;
                    TxtRwInspDt.Text = TxtInspDt.Text;
                    TxtRwPartCode.Text = TxtPartCode.Text;
                    TxtRwPartName.Text = TxtPartName.Text;
                    DTP1.Visible = false;
                    DTP2.Visible = false;
                    DTP3.Visible = false;
                    DTP4.Visible = false;
                    groupBox1.Visible = false;
                    groupBox3.Visible = false;
                    groupBox2.Visible = false;
                    BtnRej.Visible = true;
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGridRw(DtData1, "DtData1");
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnRej_Click(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (Convert.ToDouble(TxtScrab.Text) > 0)
                {
                    PnlCondAcptQty.Visible = false;
                    GrdSCInsp.Visible = false;
                    GrbRej.ForeColor = Color.Black;
                    GrbRework.Visible = false;
                    GrbRej.Visible = true;
                    GrdReject.Visible = true;
                    //GrbRej.Width = 600;
                    //GrbRej.Height = 350;
                    //GrbRej.Left = (this.Width / 2) - (GrbRej.Width / 2);
                    //GrbRej.Top = (this.Height / 3) - (GrbRej.Height / 3);
                    TxtInnRejQty.Text = TxtScrab.Text;
                    TxtRejInspNo.Text = TxtInspNo.Text;
                    TxtRejInspDt.Text = TxtInspDt.Text;
                    TxtRejPartCode.Text = TxtPartCode.Text;
                    TxtRejPartName.Text = TxtPartName.Text;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;
                    DTP1.Visible = false;
                    DTP2.Visible = false;
                    DTP3.Visible = false;
                    DTP4.Visible = false;
                    groupBox1.Visible = false;
                    groupBox3.Visible = false;
                    groupBox2.Visible = false;
                    if (DtData2.Rows.Count >= 1)
                    {
                        FillInnerGridRej(DtData2, "DtData2");
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GRNInsp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("GRNInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtRecvQ_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAccptQty_Leave(object sender, EventArgs e)
        {
            try
            {
                digit();
                if (TxtAccptQty.Text.ToString() == "")
                {
                    TxtAccptQty.Text = "0";
                }
                if (TxtRecvQty.Text != "")
                {
                    if (Convert.ToDouble(TxtInspQty.Text) < Convert.ToDouble(TxtAccptQty.Text))
                    {
                        MessageBox.Show("Accepted Quantity should not be greater then Production Quantity", SW.strCompanyName);
                        TxtAccptQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtAccptQty.Focus();
                        return;
                    }
                    else
                    {
                        Double Rej;
                        Rej = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccptQty.Text);
                        TxtRejQty.Text = Rej.ToString();
                        TxtRewQty.Text = "0";
                    }
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                }
                if (TxtRewQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccptQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAccptQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (TxtInspQty.Text != "")
                //{
                //    if (Convert.ToDouble(TxtInspQty.Text) < (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRejQty.Text) + Convert.ToDouble(TxtRewQty.Text)))
                //    {
                //        MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                //        TxtRejQty.Text = "0";
                //        TxtRejQty.Focus();
                //        return;
                //    }
                //}
                //if (TxtRejQty.Text == "0")
                //{
                //    DtData1.Rows.Clear();
                //    GrdReject.Rows.Clear();
                //}
                //if (TxtRewQty.Text == "0")
                //{
                //    DtData2.Rows.Clear();
                //    GrdRework.Rows.Clear();
                //}
               
                    if (TxtInspQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtInspQty.Text) < (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text) + Convert.ToDouble(TxtRejQty.Text)))
                        {
                            MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                            TxtRejQty.Text = "0";
                            
                            TxtRejQty.Focus();
                            return;
                        }
                        else
                        {
                            Double RJ;
                            RJ = Convert.ToDouble(TxtInspQty.Text) - (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text));
                            TxtRewQty.Text = RJ.ToString();
                        }
                    }
                    if (TxtRejQty.Text == "0")
                    {
                        DtData1.Rows.Clear();
                        GrdReject.Rows.Clear();
                    }
                    if (TxtRewQty.Text == "0")
                    {
                        DtData2.Rows.Clear();
                        GrdRework.Rows.Clear();
                    }
                }
               
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReworkQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRewQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
               // TxtInspDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtGrnDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJobCardDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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
                TxtTestCertDt.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtInspDt);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }
                //}
                //else
                //{
                //    e.Handled = false;
                //}
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInspDt.Text != "")
                {
                    if (TxtInspDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtInspDt.Text);
                        TxtInspDt.Clear();
                    }
                    else
                    {
                        if (SW1.ValidateLeafYear(TxtInspDt) == false)
                        {
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtInspDt.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                MessageBox.Show("Insp Date Should be Within the Accounting Year", SW.strCompanyName);
                                TxtInspDt.Clear();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid date");
                        }
                    }

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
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

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("GRNInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;

                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnDt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtGrnDt);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtGrnDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtGrnDt.Text != "")
                {
                    if (TxtGrnDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtGrnDt.Text);
                        TxtGrnDt.Clear();
                        TxtGrnDt.Focus();
                    }
                    else if (TxtGrnDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtGrnDt.Text), "Inspection Date") == false)
                        {
                            TxtGrnDt.Text = "";
                            TxtGrnDt.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtJobCardDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS10, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtJobCardDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtJobCardDt);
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtJobCardDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtJobCardDt.Text != "")
                {
                    if (TxtJobCardDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtJobCardDt.Text);
                        TxtJobCardDt.Clear();
                        TxtJobCardDt.Focus();
                    }
                    else if (TxtJobCardDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("JobCard Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtJobCardDt.Text), "Inspection Date") == false)
                        {
                            TxtJobCardDt.Text = "";
                            TxtJobCardDt.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtUom_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRecvQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRejQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRejQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) > 0)
                    {
                        BtnRej.Enabled = true;
                    }
                    else
                    {
                        BtnRej.Enabled = false;
                        GrdReject.Rows.Clear();
                        DtData2.Rows.Clear();
                    }
                    TxtScrab.Clear();
                    //TxtRewQty.Clear();
                }
                else
                {
                    BtnRej.Enabled = false;
                    GrdReject.Rows.Clear();
                    DtData2.Rows.Clear();
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                }
                if (TxtRewQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
                TxtScrab.Text = "0";
                //TxtRewQty.Text = "0";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRewQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspQty.Text != "")
                {
                    if (Convert.ToDouble(TxtInspQty.Text) < (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text) +Convert.ToDouble( TxtRejQty.Text)))
                    {
                        MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                        TxtRejQty.Text = "0";
                        TxtRewQty.Text = "0";
                        TxtRewQty.Focus();
                        return;
                    }
                    else
                    {
                        Double RJ;
                        RJ = Convert.ToDouble(TxtInspQty.Text) - (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text));
                        TxtRejQty.Text = RJ.ToString();
                    }
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                }
                if (TxtRewQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRewQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRewQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRewQty.Text) > 0)
                    {
                        BtnRework.Enabled = true;
                    }
                    else
                    {
                        BtnRework.Enabled = false;
                        GrdRework.Rows.Clear();
                        DtData1.Rows.Clear();
                    }
                }
                else
                {
                    BtnRework.Enabled = false;
                    GrdRework.Rows.Clear();
                    DtData1.Rows.Clear();
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                }
                if (TxtRewQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtConAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtConAccQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSampQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSampQty.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTestCertDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtTestCertDt, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTestCertDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTestCertDt);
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTestCertDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtTestCertDt.Text != "")
                {
                    if (TxtTestCertDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtTestCertDt.Text);
                        TxtTestCertDt.Clear();
                        TxtTestCertDt.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtTestCertDt.Text), "InspDt") == false)
                        {
                            TxtTestCertDt.Text = "";
                            TxtTestCertDt.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS15, LblHelpApp, 0);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int KeyDown = (int)Keys.F1;
            //    if ((int)e.KeyCode == KeyDown)
            //    {
            //        Callsearch("InsBy");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    Callsearch("InsBy");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpApp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtAppBy, LblHelpApp, 1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpApp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("InsBy");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
            //    FrmV.Show(this);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSCInsp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSCInsp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCInsp.Rows.Insert(GrdSCInsp.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSCInsp, 0, 13);
                }
                SW.SWRowHeaderNo(GrdSCInsp);
                SW.CopyAndPaste(GrdSCInsp, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejInspDt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejInspDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRejPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInnRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInnRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdReject_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReject.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }

                if (GrdReject.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
                LblInsRow2.Visible = true;

                if (Convert.ToString(GrdReject.CurrentRow.Cells[0].Value) == "")
                {
                    GrdReject.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdReject.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwInspDt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwInspDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInnRewQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInnRewQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRwPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdRework.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
                LblInsRow3.Visible = true;
                if (Convert.ToString(GrdRework.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRework.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRework.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = false;

                }
                LblInsRow3.Visible = false;

                if (GrdRework.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillInnerGridRej(DataTable DataTab, string st)
        {
            try
            {
                if (TxtRejQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdReject.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdReject.Rows.Add();
                                GrdReject.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdReject.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdReject.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdReject.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type1"].ToString();
                                GrdReject.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["OPCode"].ToString();
                                GrdReject.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["OPName"].ToString();
                                GrdReject.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["VendorCode"].ToString();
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

        private void InnerDataDelRej(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == InspectionNo))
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

        private void InnerDataDelF2Rej(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntInspNo) && (DtData2.Rows[j - 1][1].ToString() == ReasonCode))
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

        private void FillInnerGridRw(DataTable DataTab, string st)
        {
            try
            {
                if (TxtRewQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdRework.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdRework.Rows.Add();
                                GrdRework.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OperationCode"].ToString();
                                GrdRework.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["OperationName"].ToString();
                                GrdRework.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRework.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReasonName"].ToString();                                                               
                                GrdRework.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdRework.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TobeProduceTo"].ToString();
                                GrdRework.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["VendorCode"].ToString();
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

        private void InnerDataDelRw(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == InspectionNo))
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

        private void InnerDataDelF2Rw(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntInspNo) && (DtData1.Rows[j - 1][1].ToString() == ReasonCode))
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

        private bool ChkInnerGridQtyChk(DataTable DataTab, String Msg, Double RecQty)
        {
            Double InnerQty = 0;
            bool StrFlag = true;
            try
            {
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                InnerQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                    {
                        InnerQty = InnerQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                        intr += 1;
                    }
                }
                if (RecQty != InnerQty)
                {
                    MessageBox.Show(Msg + " Qty and InnerGrid Qty Mismatch", SW.strCompanyName);
                    StrFlag = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return StrFlag;
        }

        private void TxtTestCertNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTestCertNo.Text != "")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("TestCertNo", "Tbl_SCInspHD", "SCCode", TxtSCCode.Text, "Accyr", TxtAccYear.Text, "TestCertNo", TxtTestCertNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Test Certification No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtTestCertNo.Clear();
                            TxtTestCertNo.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAccptQty_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                }
                if (TxtRewQty.Text == "0")
                {
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void ArrayvalueValid()
        {
            double[] P = new double[5];
            for (int c = 6; c <= 10; c++)
            {
                if (SW.IsNumericNew(GrdSCInsp.CurrentRow.Cells[c].Value) == true)
                {
                    if (GrdSCInsp.CurrentRow.Cells[c].Value != "" && GrdSCInsp.CurrentRow.Cells[c].Value != null)
                        P[c - 6] = Convert.ToDouble(GrdSCInsp.CurrentRow.Cells[c].Value);
                }
                else
                {
                    P[c - 6] = 0;
                }

            }
            for (int k = 0; k < 5; k++)
            {
                if (P[k] == 0 || P[k] == 0)
                {
                    P[k] = 0;
                    if (P.Max() != 0)
                    {
                        P[k] = P.Max();
                    }
                }
            }
            GrdSCInsp.CurrentRow.Cells["Minimum"].Value = P.Min();
            GrdSCInsp.CurrentRow.Cells["Maximum"].Value = P.Max();
        }
        private void GrdSCInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCInsp.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                GrdSCInsp.ReadOnly = false;
                MinMaxValid();

                if (GrdSCInsp.RowCount > 0)
                {

                    ArrayvalueValid();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private bool IsDouble(String value)
        {
            Double number1;
            return Double.TryParse(value, out number1);
        }


        private void MinMaxValid()
        {
            try
            {
                Double TolMin = 0.00, TolMax = 0.00, Min = 0.00, Max = 0.00;
                for (int i = 0; i < GrdSCInsp.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 5; j < 14; j++)
                    {
                        No = IsDouble(Convert.ToString(GrdSCInsp.Rows[i].Cells[j].Value));
                        TolMin = Convert.ToDouble(GrdSCInsp.Rows[i].Cells[2].Value);
                        TolMax = Convert.ToDouble(GrdSCInsp.Rows[i].Cells[3].Value);
                        Min = TolMin;
                        Max = TolMax;
                        if (No == true)
                        {
                            if (Min > Convert.ToDouble(GrdSCInsp.Rows[i].Cells[j].Value))
                            {
                                GrdSCInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else if (Max < Convert.ToDouble(GrdSCInsp.Rows[i].Cells[j].Value))
                            {
                                GrdSCInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                GrdSCInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                                GrdSCInsp.Rows[i].Cells[j].Style.BackColor = Color.White;
                            }
                        }
                        else
                        {
                            GrdSCInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void GrdSCInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCInsp.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;

                if (GrdSCInsp.RowCount > 0)
                {
                    ArrayvalueValid();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSCInsp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCInsp);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdReject_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdReject);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdReject_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReject.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = false;
                }
                LblInsRow2.Visible = false;

                if (GrdReject.RowCount > 1)
                {
                    LblDelRow1.Visible = true;
                }
                else
                {
                    LblDelRow1.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGrnDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("GRN Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtGrnDt.Text), "Inspection Date") == false)
                    {
                        TxtGrnDt.Text = "";
                        TxtGrnDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobCardDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("JobCard Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtJobCardDt.Text), "Inspection Date") == false)
                    {
                        TxtJobCardDt.Text = "";
                        TxtJobCardDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTestCertDt.Text != "")
                {
                    if (SW.EntryDtChk("Test Certification Date", Convert.ToDateTime(TxtInspDt.Text), Convert.ToDateTime(TxtTestCertDt.Text), "InspDt") == false)
                    {
                        TxtTestCertDt.Text = "";
                        TxtTestCertDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSCInsp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayCondAcptInner(String Type, String InspNo)
        {
            try
            {
                DTCondAcptData = BL.Inspselect(Type, InspNo, "", "", "", "", "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       

        private void GrdRecp1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != "" || Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value) != null)
                {
                    if (GrdRecp1.CurrentCell.ColumnIndex == 0)
                    {
                        FrmSCInsp_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                        SW.SWFormButtonStatus(this, StrAction);

                        TxtLocationCode.Text = GrdRecp1.CurrentRow.Cells["LocationCode"].Value.ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtInspNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value));
                        DisplayRejTable("SelectRej", sp);
                        DisplayReworkTable("SelectRW", sp);
                        DisplayCondAcptInner("SelectCondAsptInner", sp);
                        DisplayDynamicPara("SelectPARA", sp);
                        tbRec.SelectedTab = Add;
                        TxtInspNo.Focus();
                    }
                    else if (GrdRecp1.CurrentCell.ColumnIndex == 1)
                    {
                        FrmSCInsp_Activated("", e);
                        StrAction = "Delete";

                        SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                        SW.SWFormButtonStatus(this, StrAction);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {


                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.Inspselect("Delete", Convert.ToString(GrdRecp1.CurrentRow.Cells["InspNo"].Value), "", "", "", "", "", "", "", "", "", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }

                            SW.SWCntrlsClear(this);
                            if (TxtLocationCode.Text == "")
                            {
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            }
                            TxtInspBy.Text = MdlAuto.StrUserName;
                            FillGrid();
                            CodeGen();

                        }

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
            try
            {
                //GrdRecp1.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.Inspselect("Fill", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);

                if (DT.Rows.Count > 0)
                {
                    GrdRecp1.DataSource = DT;
                }
                else
                {
                    GrdRecp1.DataSource = DT;
                    GrdRecp1.Refresh();
                }
                //int rows = DT.Rows.Count;
                //for (int i = 0; i < rows; i++)
                //{
                //    GrdRecp1.Rows.Add();
                //    GrdRecp1.Rows[i].Cells[0].Value = DT.Rows[i]["InspNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                //    GrdRecp1.Rows[i].Cells[2].Value = DT.Rows[i]["SCCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[3].Value = DT.Rows[i]["SCName"].ToString();
                //    GrdRecp1.Rows[i].Cells[4].Value = DT.Rows[i]["GRNNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[5].Value = DT.Rows[i]["ProdCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[6].Value = DT.Rows[i]["ProdName"].ToString();
                //  GrdRecp1.Rows[i].Cells[9].Value = DT.Rows[i]["LocationCode"].ToString();
                //}
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                //GrdRecp1.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.Inspselect("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");

                if (DT.Rows.Count > 0)
                {
                    GrdRecp1.DataSource = DT;
                }
                else
                {
                    GrdRecp1.DataSource = DT;
                    GrdRecp1.Refresh();
                }

                //int rows = DT.Rows.Count;
                //for (int i = 0; i < rows; i++)
                //{
                //    GrdRecp1.Rows.Add();
                //    GrdRecp1.Rows[i].Cells[0].Value = DT.Rows[i]["InspNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                //    GrdRecp1.Rows[i].Cells[2].Value = DT.Rows[i]["SCCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[3].Value = DT.Rows[i]["SCName"].ToString();
                //    GrdRecp1.Rows[i].Cells[4].Value = DT.Rows[i]["GRNNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[5].Value = DT.Rows[i]["ProdCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[6].Value = DT.Rows[i]["ProdName"].ToString();
                //    GrdRecp1.Rows[i].Cells[9].Value = DT.Rows[i]["LocationCode"].ToString();
                //}
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtInsp1.Clear();
                txtLocation1.Clear();
                txtItem1.Clear();
                txtSupplier1.Clear();
                txtGrn1.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtItem1.ForeColor = Color.Gray;
                txtItem1.Text = "Press F1 For Help";
                this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                txtSupplier1.ForeColor = Color.Gray;
                txtSupplier1.Text = "Press F1 For Help";
                this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                txtLocation1.ForeColor = Color.Gray;
                txtLocation1.Text = "Press F1 For Help";
                this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
                FillGrid1();
                TxtInsp1.Focus();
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
                CboDisAssemble.Tag = Convert.ToDouble(TxtRejQty.Text) > 0 ? "S DisAssemble " : "";
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SCInspHD", "InspNo", TxtLocationCode.Text + "" + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        if (CmbType.Text != "")
                        {

                            StrAction = "Save";
                            //Tmpvar();
                        }
                        else
                        {
                            MessageBox.Show("Select Inspection Type", SW.strCompanyName);
                            return;
                        }
                    }
                }
                else
                {
                    StrAction = "Update";

                    //Tmpvar();
                    if (MdlAuto.CompanyName == "CKB")
                    {                        
                            MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                            StrAction = "Update";
                            return;                      
                    }
                    else
                    {
                        if (MdlAuto.StrUpate == "0")
                        {
                            MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                            StrAction = "Update";
                            return;
                        }
                    }

                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSCInsp))
                    {
                        if (ChkInnerGridScrepQty(DtData2) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridRwQty(DtData1) == false)
                        {
                            return;
                        }
                        Double InspTotal = 0;
                        InspTotal = Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtConAccQty.Text) + Convert.ToDouble(TxtRewQty.Text) + Convert.ToDouble(TxtScrab.Text);
                        if (Convert.ToDouble(TxtInspQty.Text) == Math.Round(InspTotal, 2))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Justify the Rejection Qty is Rework Qty or Scrab Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    PnlInspParameters.Visible = false;
                    groupBox2.Visible = true;
                    flexparameters.Rows.Count = 1;
                    DtData2.Rows.Clear();
                    GrdReject.Rows.Clear();
                    GrdRework.Rows.Clear();
                    CmbJobCardType.SelectedIndex = -1;
                    GrdSCInsp.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtInsp1.Text = MdlAuto.StrUserName;
                    /// FillGrid();
                    TxtLocationCode.Focus();
                    CodeGen();
                    digit();
                    TxtInspBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInsp1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("INSPNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("INSPNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtInsp1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("INSPNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    TxtInsp1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInsp1_Enter(object sender, EventArgs e)
        {
            if (TxtInsp1.Text == "Press F1 For Help")
            {
                TxtInsp1.Text = "";
                TxtInsp1.ForeColor = Color.Black;
            }
        }

        private void TxtInsp1_Leave(object sender, EventArgs e)
        {
            if (TxtInsp1.Text.Length == 0)
            {
                TxtInsp1.Text = "Press F1 For Help";
                TxtInsp1.ForeColor = Color.LightGray;
            }
        }

        private void TxtInsp1_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmSCInsp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SCInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "SCInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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

        private void BtOkRej_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelRej(DtData2);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(TxtScrab.Text);
                for (int i = 0; i < GrdReject.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdReject.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdReject.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdReject.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReject.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReject.Rows[i].Cells[2].Value = 0.00;
                        GrdReject.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Scrap Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdReject.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRow2 = DtData2.NewRow();
                    DRow2["InspNo"] = Convert.ToString(com);
                    DRow2["ReasonCode"] = Convert.ToString(GrdReject.Rows[i].Cells[0].Value);
                    DRow2["ReasonName"] = Convert.ToString(GrdReject.Rows[i].Cells[1].Value);
                    DRow2["Qty"] = Convert.ToString(GrdReject.Rows[i].Cells[2].Value);
                    DRow2["Type1"] = Convert.ToString(GrdReject.Rows[i].Cells[3].Value);
                    DRow2["OPCode"] = Convert.ToString(GrdReject.Rows[i].Cells[4].Value);
                    DRow2["OPName"] = Convert.ToString(GrdReject.Rows[i].Cells[5].Value);
                    DRow2["VendorCode"] = Convert.ToString(GrdReject.Rows[i].Cells[6].Value);
                    DRow2["SINO"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                GrbRej.Visible = false;
                GrdSCInsp.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
                groupBox1.Visible = true;
                groupBox3.Visible = true;
                groupBox2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCanclRej_Click(object sender, EventArgs e)
        {
            try
            {
                GrdSCInsp.Visible = true;
                GrbRej.Visible = false;
                DTP1.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
                groupBox1.Visible = true;
                groupBox3.Visible = true;
                groupBox2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
                GrdReject.Rows.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void tbRec_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbRec.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdReject.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdSCInsp.Rows.Clear();
                    CmbJobCardType.SelectedIndex = -1;

                    StrAction = "Save";

                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    txtItem1.ForeColor = Color.Gray;
                    txtItem1.Text = "Press F1 For Help";
                    this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                    this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);
                    txtSupplier1.ForeColor = Color.Gray;
                    txtSupplier1.Text = "Press F1 For Help";
                    this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                    this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);
                    TxtInsp1.ForeColor = Color.Gray;
                    TxtInsp1.Text = "Press F1 For Help";
                    this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                    this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
                    txtGrn1.ForeColor = Color.Gray;
                    txtGrn1.Text = "Press F1 For Help";
                    this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                    this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                    txtLocation1.ForeColor = Color.Gray;
                    txtLocation1.Text = "Press F1 For Help";
                    this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                    this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                     
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdReject.Rows.Clear();
                        GrdRework.Rows.Clear();
                        GrdSCInsp.Rows.Clear();
                        CmbJobCardType.SelectedIndex = -1;
                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        TxtInsp1.Text = MdlAuto.StrUserName;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtLocationCode.Focus();
                        CodeGen();
                        digit();
                        TxtInspBy.Text = MdlAuto.StrUserName;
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

        private void BtnOkRew_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdRework))
                {

                    InnerDataDelRw(DtData1);
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(TxtRewQty.Text);

                    for (int i = 0; i < GrdRework.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRework.Rows[i].Cells[4].Value);
                        a = a + count;
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Operation Code should not be empty", SW.strCompanyName);
                            GrdRework.Rows[i].Cells[4].Value = 0.00;
                            GrdRework.Rows.Clear();
                            goto Skip;
                        }
                        else if (Convert.ToString(GrdRework.Rows[i].Cells[3].Value) == "" || Convert.ToString(GrdRework.Rows[i].Cells[3].Value) == null)
                        {
                            MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                            GrdRework.Rows[i].Cells[4].Value = 0.00;
                            GrdRework.Rows.Clear();
                            goto Skip;
                        }
                        else
                        {
                            if (Convert.ToDouble(VntQty) != a)
                            {
                                MessageBox.Show("Total Quantity mismatch with Rework Quantity:" + VntQty);
                                return;
                            }
                        }
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["InspNo"] = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                        DRow1["OperationCode"] = Convert.ToString(GrdRework.Rows[i].Cells[0].Value);
                        DRow1["OperationName"] = Convert.ToString(GrdRework.Rows[i].Cells[1].Value);
                        DRow1["ReasonCode"] = Convert.ToString(GrdRework.Rows[i].Cells[2].Value);
                        DRow1["ReasonName"] = Convert.ToString(GrdRework.Rows[i].Cells[3].Value);
                        DRow1["Qty"] = Convert.ToString(GrdRework.Rows[i].Cells[4].Value);
                        DRow1["TobeProduceTo"] = Convert.ToString(GrdRework.Rows[i].Cells[5].Value);
                        DRow1["VendorCode"] = Convert.ToString(GrdRework.Rows[i].Cells[6].Value);
                        DRow1["SINO"] = Convert.ToInt32(i + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    MainVisibleStatus("Enable");
                    GrbRework.Visible = false;
                    GrdSCInsp.Visible = true;
                    groupBox1.Visible = true;
                    groupBox3.Visible = true;
                    groupBox2.Visible = true;
                    DTP1.Visible = true;
                    DTP2.Visible = true;
                    DTP3.Visible = true;
                    DTP4.Visible = true;
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                Skip:
                    return;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCancelRew_Click(object sender, EventArgs e)
        {
            try
            {
                GrdSCInsp.Visible = true;
                GrbRework.Visible = false;
                GrdRework.Rows.Clear();
                MainVisibleStatus("Enable");
                DTP1.Visible = true;
                DTP2.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
                groupBox1.Visible = true;
                groupBox3.Visible = true;
                groupBox2.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
                BtnRej.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRecp1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecp1);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLocCode, LblHelp, 0);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                    }
                    else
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void Tmpvar()
        {
            try
            {
                String Tmpvar = "";
                Tmpvar = SW.SWGetTblFldExa("GrnNo", "Tbl_SCInspHD", "GrnNo", TxtGrnNo.Text, "JobCardNo", TxtJobCardNo.Text, "ScCode", TxtSCCode.Text, "LocationCode", TxtLocationCode.Text, "", "");
                if (Tmpvar != "")
                {
                    if (MessageBox.Show("This Grn No & JobCard No already Inspection", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        TxtGrnNo.Clear();
                        TxtSCCode.Clear();
                        SW.SWCntrlsClear(this);
                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        GrdRecp1.Rows.Clear();
                        GrdReject.Rows.Clear();
                        GrdRework.Rows.Clear();
                        GrdSCInsp.Rows.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScrab_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtScrab.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtScrab_Leave(object sender, EventArgs e)
        {
            try
            {
                digit();
                //if (TxtScrab.Text != "")
                //{
                //    if (Convert.ToDouble(TxtInspQty.Text) < (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text) + Convert.ToDouble(TxtScrab.Text)))
                //    {
                //        MessageBox.Show("Scrap Quantity wrong entry", SW.strCompanyName);
                //        TxtScrab.Text = "0";
                //        TxtScrab.Focus();
                //        return;
                //    }
                //else
                //{
                //    Double RJ;
                //    RJ = Convert.ToDouble(TxtInspQty.Text) - (Convert.ToDouble(TxtAccptQty.Text) + Convert.ToDouble(TxtRewQty.Text) + Convert.ToDouble(TxtScrab.Text));
                //    TxtRejQty.Text = RJ.ToString();
                //}
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnPending_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtGrpCode.Clear();
                    TxtGrpName.Clear();
                    TxtsItemName.Clear();
                    TxtSItemCode.Clear();
                    PendingGRNFill();
                    TxtSearch.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PendingGRNFill()
        {
            String Inspection = SW.SWGet_Name("SCInspection", "Tbl_QualitySettingScreen", "1", "1");
            PnlPendingGRN.Visible = true;
            PnlPendingGRN.BringToFront();
            DataTable DTPndGRn = new DataTable();
            DataTable DTPnd = new DataTable();
            if (Inspection == "1")
            {
                DTPndGRn = BL.Inspselect("FillPendingGRNWithoutJobcard", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "", "", "");
            }
            else
            {
                DTPndGRn = BL.Inspselect("FillPendingGRN", TxtLocationCode.Text, MdlAuto.StrAccFinalDate, "", "", "", "", "", "", "", "", "", "");
            }
            DataTable Dt = new DataTable();
            GrdPndGRN.Rows.Clear();
            for (int i = 0; i < DTPndGRn.Rows.Count; i++)
            {
                GrdPndGRN.Rows.Add();
                GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["SubContCode"].ToString();
                GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["SubContName"].ToString();
                GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                //GrdPndGRN.Rows[i].Cells[5].Value = SW.SWGet_Name("", "tbl_flowprocessdt", "", "");
                if (Convert.ToString(DTPndGRn.Rows[i]["RetItemName"].ToString()) == "")
                {
                    GrdPndGRN.Rows[i].Cells[6].Value = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", DTPndGRn.Rows[i]["RetItemCode"].ToString());
                    GrdPndGRN.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerPartNo", "tbl_itemhd", "ItemCode", DTPndGRn.Rows[i]["RetItemCode"].ToString());
                }
                else
                {
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["CustomerPartno"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["RetItemName"].ToString();
                }
                GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["JobCardNo"].ToString();
                GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["RecQuantity"].ToString();
                GrdPndGRN.Rows[i].Cells[9].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                GrdPndGRN.Rows[i].Cells[10].Value = DTPndGRn.Rows[i]["ProcessType"].ToString();
                /* Loading time out */
                //if (Check(DTPndGRn.Rows[i]["SCGrnNo"].ToString()) == false)
                //{
                //    DataTable dt1 = new DataTable();
                //    DataTable FlagDt = new DataTable();
                //    dt1 = BL.Autolock("SelectSCinsp", DTPnd, "", "");
                //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                //    if (flag == "1")
                //    {
                //        string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString());
                //        DateTime RevDate = Convert.ToDateTime(RevisionDate);
                //        if (RepeatedCheck(RevDate) == true)
                //        {
                //            GrdPndGRN.Rows[i].Cells[12].Value = "True";
                //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                //        }
                //        else
                //        {
                //            GrdPndGRN.Rows[i].Cells[12].Value = "False";
                //            GrdPndGRN.Rows[i].Cells[11].ReadOnly = true;
                //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                //            dt1 = BL.Autolock("UpdateSCinsp", DTPnd, DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "");

                //        }

                //    }

                //    else
                //    {

                //        GrdPndGRN.Rows[i].Cells[12].Value = "False";
                //        GrdPndGRN.Rows[i].Cells[11].ReadOnly = true;
                //        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                //        DRow3 = DtData3.NewRow();
                //        DRow3["Type"] = "Subcontractor Inspection";
                //        DRow3["TransactionNo"] = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                //        DRow3["TransactionDate"] = DTPndGRn.Rows[i]["SCGrnDate"];
                //        DRow3["CustomerCode"] = DTPndGRn.Rows[i]["SubContCode"].ToString();
                //        DRow3["ItemCode"] = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                //        DRow3["Flag"] = 0;
                //        DRow3["SINO"] = Convert.ToInt32(i + 1);
                //        DtData3.Rows.Add(DRow3);
                //        DtAllocate3 = DtData3;
                //    }
                //}


                //else
                //{
                //    GrdPndGRN.Rows[i].Cells[12].Value = "True";
                //}


            }
            /* Loading time out */
            //Dt = BL.Autolock("SCInspInsert", DtAllocate3, "", "");
            //DtData3.Rows.Clear();
            //DtAllocate3.Rows.Clear();
        }

        private void TxtSearch_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Down)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        GrdPndGRN.Focus();
                        GrdPndGRN.Rows[0].Selected = true;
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

        private void TxtSearch_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar == 13)
                {
                    if (GrdPndGRN.Rows.Count > 0)
                    {
                        SetDispVar();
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

        protected void SetDispVar()
        {
            if (GrdPndGRN.Rows.Count > 0 && GrdPndGRN.SelectedCells.Count > 0)
            {
                GrdPndGRN.CurrentRow.Cells[0].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[0].Value);
                if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                {
                    GrdPndGRN.CurrentRow.Cells[1].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[1].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                {
                    GrdPndGRN.CurrentRow.Cells[2].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[2].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                {
                    GrdPndGRN.CurrentRow.Cells[3].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[3].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                {
                    GrdPndGRN.CurrentRow.Cells[4].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[4].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                {
                    GrdPndGRN.CurrentRow.Cells[5].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[5].Value);
                }
                if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                {
                    GrdPndGRN.CurrentRow.Cells[6].Value = Convert.ToString(GrdPndGRN.Rows[GrdPndGRN.CurrentRow.Index].Cells[6].Value);
                }
                //selFlag = true;
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSearch.Text != "")
            //    {
            //        AddPndGRNList();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        protected void AddPndGRNList()
        {
            if (TxtSItemCode.Text == "" && TxtGrpCode.Text == "")
            {
                SW.SWComSearch("select DISTINCT a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,a.RecQuantity,a.PndQty,a.ProcessType from ViwScInpsPend a where a.LocationCode='" + TxtLocationCode.Text + "' and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.SCGrnNo", "a.SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubContName", "SubContractor Name", "a.RetItemCode", "Part Code", "a.RetItemName", "Part Name", "a.JobCardNo", "JobCard No", "a.RecQuantity", "Pending Qty", "", 0, "");
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                DataTable Dt = new DataTable();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["SubContName"].ToString();
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdPndGRN.Rows[i].Cells[9].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                        GrdPndGRN.Rows[i].Cells[10].Value = ds.Tables[0].Rows[i]["ProcessType"].ToString();
                        //if (Check(ds.Tables[0].Rows[i]["SCGrnNo"].ToString()) == false)
                        //{
                        //    DataTable dt1 = new DataTable();
                        //    DataTable FlagDt = new DataTable();
                        //    dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        //    if (flag == "1")
                        //    {
                        //        string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString());
                        //        DateTime RevDate = Convert.ToDateTime(RevisionDate);
                        //        if (RepeatedCheck(RevDate) == true)
                        //        {
                        //            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                        //        }
                        //        else
                        //        {
                        //            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                        //            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                        //            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                        //            dt1 = BL.Autolock("UpdateSCinsp", Dt, ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "");

                        //        }

                        //    }

                        //    else
                        //    {

                        //        GrdPndGRN.Rows[i].Cells[10].Value = "False";
                        //        GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                        //        GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                        //        //DRow3 = DtData3.NewRow();
                        //        //DRow3["Type"] = "Subcontractor Inspection";
                        //        //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                        //        //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["SCGrnDate"];
                        //        //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                        //        //DRow3["Flag"] = 0;
                        //        //DRow3["SINO"] = Convert.ToInt32(i + 1);
                        //        //DtData3.Rows.Add(DRow3);
                        //        //DtAllocate3 = DtData3;
                        //    }
                        //}


                        //else
                        //{
                        //    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        //}
                    }

                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
            else if (TxtSItemCode.Text != "" && TxtGrpCode.Text == "")
            {
                SW.SWComSearch("select DISTINCT a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,b.RecQuantity,a.PndQty from ViwSCInspPnd a,Tbl_SCGrnDt b,ViwItemAllDetails c where a.LocationCode='" + TxtLocationCode.Text + "' and a.RetItemCode='" + TxtSItemCode.Text + "' and a.RetItemCode=c.ItemCode and a.SCGrnNo = b.SCGrnNo and a.RetItemCode = b.RetItemCode and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.SCGrnNo", "a.SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubContName", "SubContractor Name", "a.RetItemCode", "Part Code", "a.RetItemName", "Part Name", "a.JobCardNo", "JobCard No", "a.PndQty", "Pending Qty", "", 0, "");
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                DataTable Dt = new DataTable();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["SubContName"].ToString();
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();

                        if (Check(ds.Tables[0].Rows[i]["SCGrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateSCinsp", Dt, ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                //DRow3 = DtData3.NewRow();
                                //DRow3["Type"] = "Subcontractor Inspection";
                                //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                                //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["SCGrnDate"];
                                //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                                //DRow3["Flag"] = 0;
                                //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                //DtData3.Rows.Add(DRow3);
                                //DtAllocate3 = DtData3;
                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
                    }


                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
            else if (TxtSItemCode.Text == "" && TxtGrpCode.Text != "")
            {
                String a = "select * from(select DISTINCT a.LocationCode,a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,max(b.RecQuantity) as RecQuantity,a.PndQty  from ViwSCInspPnd a,Tbl_SCGrnDt b where  a.SCGrnNo=b.SCGrnNo and a.RetItemCode=b.RetItemCode and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) group By a.LocationCode,a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,a.PndQty) as a";
                SW.SWComSearch(a, "ITEMK", "SCGrnNo", "SCGrnDate", this, "", "GRN No", "GRN Date", "Desc", "SubContName", "SubContractor Name", "RetItemCode", "Part Code", "RetItemName", "Part Name", "JobCardNo", "JobCard No", "PndQty", "Pending Qty", "", 0, "");
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                DataTable Dt = new DataTable();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["SubContName"].ToString();
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                        if (Check(ds.Tables[0].Rows[i]["SCGrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateSCinsp", Dt, ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                //DRow3 = DtData3.NewRow();
                                //DRow3["Type"] = "Subcontractor Inspection";
                                //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                                //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["SCGrnDate"];
                                //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                                //DRow3["Flag"] = 0;
                                //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                //DtData3.Rows.Add(DRow3);
                                //DtAllocate3 = DtData3;
                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
                    }

                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
            else if (TxtSItemCode.Text != "" && TxtGrpCode.Text != "")
            {
                SW.SWComSearch("select DISTINCT a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,b.RecQuantity,a.PndQty from ViwSCInspPnd a,Tbl_SCGrnDt b,ViwItemAllDetails c where a.LocationCode='" + TxtLocationCode.Text + "' and a.RetItemCode='" + TxtSItemCode.Text + "' and c.MainGroup ='" + TxtGrpCode.Text + "' and a.RetItemCode=c.ItemCode and a.SCGrnNo = b.SCGrnNo and a.RetItemCode = b.RetItemCode and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.SCGrnNo", "a.SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubContName", "SubContractor Name", "a.RetItemCode", "Part Code", "a.RetItemName", "Part Name", "a.JobCardNo", "JobCard No", "a.PndQty", "Pending Qty", "", 0, "");
                if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
                {
                    if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                    }
                }
                else
                {
                    if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                        {
                            MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                        {
                            MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                        {
                            MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                        {
                            MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                        {
                            MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                        else
                        {
                            MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                        }
                    }
                }

                SqlDataAdapter da = default(SqlDataAdapter);
                DataSet ds = new DataSet();
                DataTable Dt = new DataTable();
                SqlConnection co = SW.SwotConnection();
                da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
                da.Fill(ds, "ListItems");
                if (ds.Tables[0].Rows.Count > 0)
                {
                    LblNoRecordFound.Visible = false;
                    GrdPndGRN.Rows.Clear();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdPndGRN.Rows.Add();
                        GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["SubContName"].ToString();
                        GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                        if (Check(ds.Tables[0].Rows[i]["SCGrnNo"].ToString()) == false)
                        {
                            DataTable dt1 = new DataTable();
                            DataTable FlagDt = new DataTable();
                            dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                            string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                            if (flag == "1")
                            {
                                string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString());
                                DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                if (RepeatedCheck(RevDate) == true)
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                                }
                                else
                                {
                                    GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                    GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                    GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                    dt1 = BL.Autolock("UpdateSCinsp", Dt, ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "");

                                }

                            }

                            else
                            {

                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                                //DRow3 = DtData3.NewRow();
                                //DRow3["Type"] = "Subcontractor Inspection";
                                //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                                //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["SCGrnDate"];
                                //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                                //DRow3["Flag"] = 0;
                                //DRow3["SINO"] = Convert.ToInt32(i + 1);
                                //DtData3.Rows.Add(DRow3);
                                //DtAllocate3 = DtData3;
                            }
                        }


                        else
                        {
                            GrdPndGRN.Rows[i].Cells[10].Value = "True";
                        }
                    }

                }
                else
                {
                    GrdPndGRN.Rows.Clear();
                    LblNoRecordFound.Visible = true;
                }
                TxtSearch.Focus();
            }
        }

        private void BtnPndGRN_Click(object sender, EventArgs e)
        {
            TxtSearch.Clear();
            TxtSearch.Clear();
            TxtGrpCode.Clear();
            TxtGrpName.Clear();
            TxtSItemCode.Clear();
            TxtsItemName.Clear();

            string Sql = "select SCGrnNo,JobCardNo,RetItemCode,Sum(RecQuantity)as RecQuantity  from Tbl_SCGrnDt  where  JobCardNo<>'' Group by SCGrnNo,JobCardNo,RetItemCode";
            //SW.SWComSearch("select DISTINCT a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,b.RecQuantity,a.PndQty from ViwSCInspPnd a,'" + Sql + " as  b where a.LocationCode='" + TxtLocationCode.Text + "'  and a.SCGrnNo = b.SCGrnNo and  a.JobCardNo=b.JobCardNo and a.RetItemCode = b.RetItemCode and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.SCGrnNo", "a.SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubContName", "SubContractor Name", "a.RetItemCode", "Part Code", "a.RetItemName", "Part Name", "a.JobCardNo", "JobCard No", "a.PndQty", "Pending Qty", "", 0, "");
            SW.SWComSearch("select DISTINCT a.SCGrnNo,a.SCGrnDate,a.SubContCode,a.SubContName,a.RetItemCode,a.RetItemName,a.JobCardNo,b.RecQuantity,a.PndQty from ViwSCInspPnd a,(" + Sql + ") as  b where a.LocationCode='" + TxtLocationCode.Text + "'  and a.SCGrnNo = b.SCGrnNo and  a.JobCardNo=b.JobCardNo and a.RetItemCode = b.RetItemCode and a.SCGrnDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "ITEMK", "a.SCGrnNo", "a.SCGrnDate", this, "where", "GRN No", "GRN Date", "Desc", "a.SubContName", "SubContractor Name", "a.RetItemCode", "Part Code", "a.RetItemName", "Part Name", "a.JobCardNo", "JobCard No", "a.PndQty", "Pending Qty", "", 0, "");
            if (string.IsNullOrEmpty(TxtSearch.Text.Trim()))
            {
                if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()) && !string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder + ",") + MdlAuto.TmpSortFld1 + " ") + MdlAuto.TmpOrder;
                }
                else if (!string.IsNullOrEmpty(MdlAuto.TmpSortFld.Trim()))
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.TmpSortFld + " ") + MdlAuto.TmpOrder;
                }
                else
                {
                    MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " order by ") + MdlAuto.Sfield1 + " ") + MdlAuto.TmpOrder;
                }
            }
            else
            {
                if (MdlAuto.tmpSub.ToUpper() == ("Where").ToUpper())
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " and (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
                else
                {
                    if (!string.IsNullOrEmpty(MdlAuto.Sfield7))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield7 + " Like '%") + TxtSearch.Text.Trim() + "%' )";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield6))
                    {
                        MdlAuto.strSelectSQL = ((((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield6 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield5))
                    {
                        MdlAuto.strSelectSQL = ((((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield5 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield4))
                    {
                        MdlAuto.strSelectSQL = ((((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield4 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield3))
                    {
                        MdlAuto.strSelectSQL = ((((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield3 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else if (!string.IsNullOrEmpty(MdlAuto.Sfield2))
                    {
                        MdlAuto.strSelectSQL = ((((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%'" + " Or ") + MdlAuto.Sfield2 + " Like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                    else
                    {
                        MdlAuto.strSelectSQL = ((MdlAuto.strselectQuery + " where (") + MdlAuto.Sfield1 + " like '%") + TxtSearch.Text.Trim() + "%')";
                    }
                }
            }

            SqlDataAdapter da = default(SqlDataAdapter);
            DataSet ds = new DataSet();
            DataTable Dt = new DataTable();

            SqlConnection co = SW.SwotConnection();
            da = new SqlDataAdapter(MdlAuto.strSelectSQL, co);
            da.Fill(ds, "ListItems");
            if (ds.Tables[0].Rows.Count > 0)
            {
                LblNoRecordFound.Visible = false;
                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["SubContName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["RetItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["RetItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["JobCardNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["RecQuantity"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["PndQty"].ToString();
                    if (Check(ds.Tables[0].Rows[i]["SCGrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", ds.Tables[0].Rows[i]["SCGrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateSCinsp", Dt, ds.Tables[0].Rows[i]["SCGrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Subcontractor Inspection";
                            //DRow3["TransactionNo"] = ds.Tables[0].Rows[i]["SCGrnNo"].ToString();
                            //DRow3["TransactionDate"] = ds.Tables[0].Rows[i]["SCGrnDate"];
                            //DRow3["CustomerCode"] = ds.Tables[0].Rows[i]["SubContCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }

            }
            else
            {
                GrdPndGRN.Rows.Clear();
                LblNoRecordFound.Visible = true;
            }
            TxtSearch.Focus();
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPendingGRN.Visible = false;
            PnlPendingGRN.SendToBack();
        }

        private void GrdPndGRN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdPndGRN.CurrentCell.ColumnIndex == 11 && Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) != "")
            {
                //if (Convert.ToString(GrdPndGRN.CurrentRow.Cells[11].Value) == "True")
                //{
                TxtPendingGrn.Clear(); TxtInspQty.Clear();
                PnlPendingGRN.Visible = false;
                PnlPendingGRN.SendToBack();
                TxtGrnNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value);
                TxtGrnDt.Text = (Convert.ToDateTime(GrdPndGRN.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy"));
                string Entrydate = SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "ScGrnNo", TxtGrnNo.Text);
                String Time = "";
                if (Entrydate != "")
                {
                    Time = Convert.ToDateTime(Entrydate).ToString("hh:mm tt");
                }
                if (Entrydate == "")
                {
                    string Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_ProductionGrnHd", "ProductionGrnNo", TxtGrnNo.Text);
                    if (Entrydate1 != "")
                    {
                        //string Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_ProductionGrnHd", "ProductionGrnNo", TxtGrnNo.Text);
                        Time = Convert.ToDateTime(Entrydate1).ToString("hh:mm tt");
                    }
                    else
                    {
                        Entrydate1 = SW.SWGet_Name("EntryDate", "tbl_retgrnhd", "GrnNo", TxtGrnNo.Text);
                        Time = Convert.ToDateTime(Entrydate1).ToString("hh:mm tt");
                    }
                }
                if (Time == "12:00 AM")
                {
                    TxtGrnTime.Text = "";
                }
                else
                {
                    TxtGrnTime.Text = Time;
                }
                TxtSCCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[2].Value);
                TxtSCName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[3].Value);
                TxtPartCode.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[4].Value);
                txtCustPart.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[5].Value);
                TxtPartName.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[6].Value);
                String Inspection = SW.SWGet_Name("SCInspection", "Tbl_QualitySettingScreen", "1", "1");
                if (Inspection == "1")
                {
                    TxtJobCardNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value);
                }
                else
                {
                    TxtJobCardNo.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[7].Value);
                }

                TxtSCDCNo.Text = SW.SWGet_Name("scdcno", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text);
                //TxtSCDCDate.Text = Convert.ToDateTime(SW.SWGet_Name("scdcdate", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text)).ToString("dd/MM/yyyy");
                     string a =SW.SWGet_Name("scdcdate", "Tbl_SCGrnHd", "scgrnno", TxtGrnNo.Text);

                     if (a == "")
                {
                   TxtSCDCDate.Text ="";
                }
                else
                {
                    TxtSCDCDate.Text = (Convert.ToDateTime(a).ToString("dd/MM/yyyy"));
                }
 

                //txtProcessType.Text = SW.SWGet_NameThree("ProcessType", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "JobCardNo", TxtJobCardNo.Text, "RetItemCode", TxtPartCode.Text);
                txtProcessType.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[10].Value); 
                if (txtProcessType.Text == "")
                {
                    MessageBox.Show("Process Type Should Be Must", SW.strCompanyName);
                    return;
                }

                if (Convert.ToString(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[7].Value))) == "")
                {
                    TxtJobCardDt.Text = "";
                }
                else
                {
                    TxtJobCardDt.Text = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "viwJobCard", "SubAssJobCardNo", Convert.ToString(GrdPndGRN.CurrentRow.Cells[7].Value))).ToString("dd/MM/yyyy");
                }
                TxtRecvQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                TxtPendingGrn.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[9].Value);
                TxtUom.Text = SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", TxtPartCode.Text);
                TxtCategory.Text = SW.SWGetTblFld("Category", "ViwItemAllDetails ", "ItemCode", TxtPartCode.Text, "", "", "", "");
                DisplayPartSpec(TxtPartCode.Text);
                digit();
                TxtInspQty.Focus();
                  DataSet DS = new DataSet();
                  DS = BL.Qualitysettingscreen("SelectDynamicPara", "");
                 int row = DS.Tables[0].Rows.Count;
                 if (row > 0)
                 {
                     if (Convert.ToString(DS.Tables[0].Rows[0]["DynamicPara"]) == "1")
                     {

                         PnlInspParameters.Visible = true;
                         groupBox2.Visible = false;

                         DataTable InspParam = new DataTable();
                         TxtRecvQty.Text = Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value);
                         Double QQty = 0;
                         InspParam = BL.Inspselect("FillITEMPARA", TxtPartCode.Text, "", "", "", "", "", "", "", "", "", "", "");
                         
                             flexparameters.Rows.Count = 2;
                             flexparameters.Rows.Fixed = 2;
                             flexparameters.Cols.Count = 0;
                             flexparameters.Cols.Count += 1;
                             flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                             flexparameters.Cols.Count += 1;
                             flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                             if (InspParam.Rows.Count > 0)
                             {
                                 for (int i = 0; i < InspParam.Rows.Count; i++)
                                 {
                                     flexparameters.Cols.Count += 1;
                                     flexparameters[0, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Characterstics"].ToString();
                                    flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Tolerancemax"].ToString() + "|" + InspParam.Rows[i]["Tolerancemin"].ToString();

                                 }
                             }
                             if (Convert.ToDouble(Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value)) > 0)
                             {
                                 QQty = Convert.ToDouble(Convert.ToString(GrdPndGRN.CurrentRow.Cells[8].Value));
                                 for (int k = 0; k < QQty; k++)
                                 {
                                     flexparameters.Rows.Count += 1;
                                     flexparameters[flexparameters.Rows.Count - 1, 1] = "P" + Convert.ToString(k + 1);
                                     
                                 }
                             }
                             SW.SWRowHeaderNocomp(flexparameters);
                         
                     }

                     else
                     {
                         PnlInspParameters.Visible = false;
                     }
                 }

                //}
                //else
                //{
                //    MessageBox.Show("This GRN No" + " " + Convert.ToString(GrdPndGRN.CurrentRow.Cells[0].Value) + " is blocked", SW.strCompanyName);
                //}
            }
        }

        private void GrdPndGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPndGRN);
        }

        private void TxtInspDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtGrpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrpName_TextChanged(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text == "")
            {
                DataTable DTPndGRn = new DataTable();
                // DTPndGRn = BL.Inspselect("FillPendingGRN", TxtLocationCode.Text);
                DTPndGRn = BL.Inspselect("FillPendingGroup", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", MdlAuto.StrAccFinalDate, "", "");

                DataTable Dt = new DataTable();
                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["SubContCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["SubContName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["RetItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["JobCardNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["RecQuantity"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                    if (Check(DTPndGRn.Rows[i]["SCGrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateSCinsp", Dt, DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Subcontractor Inspection";
                            //DRow3["TransactionNo"] = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                            //DRow3["TransactionDate"] = DTPndGRn.Rows[i]["SCGrnDate"];
                            //DRow3["CustomerCode"] = DTPndGRn.Rows[i]["SubContCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }

            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable Dt = new DataTable();
                // DTPndGRn = BL.Inspselect("FillPendingGRN", TxtLocationCode.Text);
                DTPndGRn = BL.Inspselect("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", MdlAuto.StrAccFinalDate, "", "");


                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["SubContCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["SubContName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["RetItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["JobCardNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["RecQuantity"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                    if (Check(DTPndGRn.Rows[i]["SCGrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateSCinsp", Dt, DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Subcontractor Inspection";
                            //DRow3["TransactionNo"] = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                            //DRow3["TransactionDate"] = DTPndGRn.Rows[i]["SCGrnDate"];
                            //DRow3["CustomerCode"] = DTPndGRn.Rows[i]["SubContCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }
                Dt = BL.Autolock("Insert", DtAllocate3, "", "");
                DtData3.Rows.Clear();
                DtAllocate3.Rows.Clear();
            }
        }

        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("selectItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("selectItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsItemName_TextChanged(object sender, EventArgs e)
        {
            if (TxtGrpCode.Text == "")
            {
                DataTable Dt = new DataTable();
                DataTable DTPndGRn = new DataTable();
                // DTPndGRn = BL.Inspselect("FillPendingGRN", TxtLocationCode.Text);
                DTPndGRn = BL.Inspselect("FillPendingItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", MdlAuto.StrAccFinalDate, "", "");

                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["SubContCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["SubContName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["RetItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["JobCardNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["RecQuantity"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                    if (Check(DTPndGRn.Rows[i]["SCGrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateSCinsp", Dt, DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Subcontractor Inspection";
                            //DRow3["TransactionNo"] = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                            //DRow3["TransactionDate"] = DTPndGRn.Rows[i]["SCGrnDate"];
                            //DRow3["CustomerCode"] = DTPndGRn.Rows[i]["SubContCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }

            }
            else
            {
                DataTable DTPndGRn = new DataTable();
                DataTable Dt = new DataTable();
                // DTPndGRn = BL.Inspselect("FillPendingGRN", TxtLocationCode.Text);
                DTPndGRn = BL.Inspselect("FillPendingGroupItem", TxtLocationCode.Text, TxtGrpCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", MdlAuto.StrAccFinalDate, "", "");


                GrdPndGRN.Rows.Clear();
                for (int i = 0; i < DTPndGRn.Rows.Count; i++)
                {
                    GrdPndGRN.Rows.Add();
                    GrdPndGRN.Rows[i].Cells[0].Value = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[1].Value = Convert.ToDateTime(DTPndGRn.Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                    GrdPndGRN.Rows[i].Cells[2].Value = DTPndGRn.Rows[i]["SubContCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[3].Value = DTPndGRn.Rows[i]["SubContName"].ToString();
                    GrdPndGRN.Rows[i].Cells[4].Value = DTPndGRn.Rows[i]["RetItemCode"].ToString();
                    GrdPndGRN.Rows[i].Cells[5].Value = DTPndGRn.Rows[i]["RetItemName"].ToString();
                    GrdPndGRN.Rows[i].Cells[6].Value = DTPndGRn.Rows[i]["JobCardNo"].ToString();
                    GrdPndGRN.Rows[i].Cells[7].Value = DTPndGRn.Rows[i]["RecQuantity"].ToString();
                    GrdPndGRN.Rows[i].Cells[8].Value = DTPndGRn.Rows[i]["PndQty"].ToString();
                    if (Check(DTPndGRn.Rows[i]["SCGrnNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSCinsp", Dt, "", "");
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "Type", "Subcontractor Inspection");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_Name("EntryDate", "tbl_pending", "TransNo", DTPndGRn.Rows[i]["SCGrnNo"].ToString());
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == true)
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "True";
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.White;
                            }
                            else
                            {
                                GrdPndGRN.Rows[i].Cells[10].Value = "False";
                                GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                                GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;
                                dt1 = BL.Autolock("UpdateSCinsp", Dt, DTPndGRn.Rows[i]["SCGrnNo"].ToString(), "");

                            }

                        }

                        else
                        {

                            GrdPndGRN.Rows[i].Cells[10].Value = "False";
                            GrdPndGRN.Rows[i].Cells[9].ReadOnly = true;
                            GrdPndGRN.Rows[i].DefaultCellStyle.BackColor = Color.LightCoral;

                            //DRow3 = DtData3.NewRow();
                            //DRow3["Type"] = "Subcontractor Inspection";
                            //DRow3["TransactionNo"] = DTPndGRn.Rows[i]["SCGrnNo"].ToString();
                            //DRow3["TransactionDate"] = DTPndGRn.Rows[i]["SCGrnDate"];
                            //DRow3["CustomerCode"] = DTPndGRn.Rows[i]["SubContCode"].ToString();
                            //DRow3["Flag"] = 0;
                            //DRow3["SINO"] = Convert.ToInt32(i + 1);
                            //DtData3.Rows.Add(DRow3);
                            //DtAllocate3 = DtData3;
                        }
                    }


                    else
                    {
                        GrdPndGRN.Rows[i].Cells[10].Value = "True";
                    }
                }

            }
        }

        private void SFill()
        {
            try
            {

                //GrdRecp1.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.Inspselect("TextChanged", TxtInsp1.Text, "", "", txtGrn1.Text, txtItem1.Text, txtSupplier1.Text, txtLocation1.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");
                GrdRecp1.DataSource = DT;
                //int rows = DT.Rows.Count;
                //GrdRecp1.Rows.Clear();
                //for (int i = 0; i < rows; i++)
                //{
                //    GrdRecp1.Rows.Add();
                //    GrdRecp1.Rows[i].Cells[0].Value = DT.Rows[i]["InspNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspDt"]).ToString("dd/MM/yyyy");
                //    GrdRecp1.Rows[i].Cells[2].Value = DT.Rows[i]["SCCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[3].Value = DT.Rows[i]["SCName"].ToString();
                //    GrdRecp1.Rows[i].Cells[4].Value = DT.Rows[i]["GRNNo"].ToString();
                //    GrdRecp1.Rows[i].Cells[5].Value = DT.Rows[i]["ProdCode"].ToString();
                //    GrdRecp1.Rows[i].Cells[6].Value = DT.Rows[i]["ProdName"].ToString();
                //    GrdRecp1.Rows[i].Cells[9].Value = DT.Rows[i]["LocationCode"].ToString();
                //}
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }
        private void Emp()
        {
            if (txtItem1.Text == "Press F1 For Help")
            {
                txtItem1.Text = "";
            }
            if (txtSupplier1.Text == "Press F1 For Help")
            {
                txtSupplier1.Text = "";
            }
            if (TxtInsp1.Text == "Press F1 For Help")
            {
                TxtInsp1.Text = "";
            }
            if (txtGrn1.Text == "Press F1 For Help")
            {
                txtGrn1.Text = "";
            }
            if (txtLocation1.Text == "Press F1 For Help")
            {
                txtLocation1.Text = "";
            }
        }

        private void Emp1()
        {
            if (txtItem1.Text == "")
            {
                txtItem1.ForeColor = Color.Gray;
                txtItem1.Text = "Press F1 For Help";
                this.txtItem1.Leave += new System.EventHandler(this.txtItem1_Leave);
                this.txtItem1.Enter += new System.EventHandler(this.txtItem1_Enter);

            }
            if (txtSupplier1.Text == "")
            {
                txtSupplier1.ForeColor = Color.Gray;
                txtSupplier1.Text = "Press F1 For Help";
                this.txtSupplier1.Leave += new System.EventHandler(this.txtSupplier1_Leave);
                this.txtSupplier1.Enter += new System.EventHandler(this.txtSupplier1_Enter);

            }
            if (TxtInsp1.Text == "")
            {
                TxtInsp1.ForeColor = Color.Gray;
                TxtInsp1.Text = "Press F1 For Help";
                this.TxtInsp1.Leave += new System.EventHandler(this.TxtInsp1_Leave);
                this.TxtInsp1.Enter += new System.EventHandler(this.TxtInsp1_Enter);
            }

            if (txtGrn1.Text == "")
            {
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            }
            if (txtLocation1.Text == "")
            {
                txtLocation1.ForeColor = Color.Gray;
                txtLocation1.Text = "Press F1 For Help";
                this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
            }
        }

        private void txtLocation1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtLocation1_Enter(object sender, EventArgs e)
        {
            if (txtLocation1.Text == "Press F1 For Help")
            {
                txtLocation1.Text = "";
                txtLocation1.ForeColor = Color.Black;
            }
        }

        private void txtLocation1_Leave(object sender, EventArgs e)
        {
            if (txtLocation1.Text.Length == 0)
            {
                txtLocation1.Text = "Press F1 For Help";
                txtLocation1.ForeColor = Color.LightGray;
            }
        }

        private void txtLocation1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtLocation1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtLocation1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtLocation1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Grn1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_Enter(object sender, EventArgs e)
        {
            if (txtGrn1.Text == "Press F1 For Help")
            {
                txtGrn1.Text = "";
                txtGrn1.ForeColor = Color.Black;
            }
        }

        private void txtGrn1_Leave(object sender, EventArgs e)
        {
            if (txtGrn1.Text.Length == 0)
            {
                txtGrn1.Text = "Press F1 For Help";
                txtGrn1.ForeColor = Color.LightGray;
            }
        }

        private void txtGrn1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtGrn1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtGrn1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtItem1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtItem1_Enter(object sender, EventArgs e)
        {
            if (txtItem1.Text == "Press F1 For Help")
            {
                txtItem1.Text = "";
                txtItem1.ForeColor = Color.Black;
            }
        }

        private void txtItem1_Leave(object sender, EventArgs e)
        {
            if (txtItem1.Text.Length == 0)
            {
                txtItem1.Text = "Press F1 For Help";
                txtItem1.ForeColor = Color.LightGray;
            }
        }

        private void txtItem1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtItem1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtItem1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtItem1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtSupplier1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Supplier1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtSupplier1_Enter(object sender, EventArgs e)
        {
            if (txtSupplier1.Text == "Press F1 For Help")
            {
                txtSupplier1.Text = "";
                txtSupplier1.ForeColor = Color.Black;
            }
        }

        private void txtSupplier1_Leave(object sender, EventArgs e)
        {
            if (txtSupplier1.Text.Length == 0)
            {
                txtSupplier1.Text = "Press F1 For Help";
                txtSupplier1.ForeColor = Color.LightGray;
            }
        }

        private void txtSupplier1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtSupplier1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtSupplier1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtSupplier1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void Dtp5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(Dtp5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp5_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp6_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPendingGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtPendingGrn.Text), e);
        }

        private void TxtInspQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtInspQty.Text), e);
        }

        private void TxtRecvQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInspQty.Text.ToString() == "")
                {
                    TxtInspQty.Text = "0";
                }
                if (TxtRecvQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRecvQty.Text) < Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Inspection Quantity should not be greater then Received Quantity", SW.strCompanyName);
                        TxtInspQty.Text = "0";
                        TxtRejQty.Text = "0";
                        TxtInspQty.Focus();
                        return;
                    }
                    else
                    {
                        Double PndGRN;
                        PndGRN = Convert.ToDouble(TxtRecvQty.Text) - Convert.ToDouble(TxtInspQty.Text);
                        TxtPendingGrn.Text = Math.Round(PndGRN, 2).ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtInspQty.Text != "")
            {
                if (Convert.ToDouble(TxtInspQty.Text) > 0)
                {
                    TxtAccptQty.Text = TxtInspQty.Text;
                    TxtConAccQty.Text = "0";
                    TxtRewQty.Text = "0";
                    TxtScrab.Text = "0";
                    TxtRejQty.Text = "0";
                }
            }
        }

        private void TxtInspQty_Leave(object sender, EventArgs e)
        {
            String Inspection = SW.SWGet_Name("SCInspection", "Tbl_QualitySettingScreen", "1", "1");
            string PendingGRN = "0";
            if (TxtInspQty.Text.ToString() == "")
            {
                TxtInspQty.Text = "0";
            }
            double OldQty = Convert.ToDouble(SW.SWGetTblFld("InpectionQty", "Tbl_SCInspHD", "InspNo", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, "", "", "", ""));

            if (Inspection == "1")
            {
                PendingGRN = SW.SWGet_NameThree("PndQty", "ViwFillPendingGRNWithoutJobcard", "SCGrnNo", TxtGrnNo.Text, "RetItemCode", TxtPartCode.Text, "ProcessType", txtProcessType.Text);
            }
            else
            {
                //PendingGRN = SW.SWGet_NameThree("PndQty", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "RetItemCode", TxtPartCode.Text, "ProcessType", txtProcessType.Text);
                PendingGRN = SW.SWGet_NameFour("PndQty", "ViwSCInspPnd", "SCGrnNo", TxtGrnNo.Text, "RetItemCode", TxtPartCode.Text, "ProcessType", txtProcessType.Text, "JobCardNo",TxtJobCardNo.Text );
            
            }


            if (Convert.ToDouble(TxtInspQty.Text) > 0)
            {
                if (string.IsNullOrEmpty(PendingGRN))
                {
                    PendingGRN = "0.0";
                }

                if ((Convert.ToDouble(PendingGRN) + Convert.ToDouble(OldQty)) < Convert.ToDouble(TxtInspQty.Text))
                {
                    MessageBox.Show("Inspection Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                    TxtInspQty.Text = "0";
                    TxtAccptQty.Text = "0";
                    TxtConAccQty.Text = "0";
                    TxtRejQty.Text = "0";
                    TxtRewQty.Text = "0";
                    TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PendingGRN), 2).ToString();
                    TxtInspQty.Focus();
                    return;
                }
                else
                {
                    TxtPendingGrn.Text = (Convert.ToDouble(PendingGRN) - Convert.ToDouble(TxtInspQty.Text)).ToString();
                }
            }
            else
            {
                TxtAccptQty.Text = "0";
                TxtConAccQty.Text = "0";
                TxtRejQty.Text = "0";
                TxtRewQty.Text = "0";
                TxtPendingGrn.Text = Math.Round(Convert.ToDecimal(PendingGRN), 2).ToString();
            }

        }

        private void TxtConAccQty_Validated(object sender, EventArgs e)
        {
            if (TxtConAccQty.Text != "")
            {
                digit();
                Double AccQty = 0;
                if (TxtAccptQty.Text != "")
                {
                    if (Convert.ToDouble(TxtAccptQty.Text) > Convert.ToDouble(TxtConAccQty.Text))
                    {
                        TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccptQty.Text) - Convert.ToDouble(TxtConAccQty.Text)), 2).ToString();
                        //TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtConAccQty.Text)), 2).ToString();
                    }
                    else
                    {
                        TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtConAccQty.Text) - Convert.ToDouble(TxtAccptQty.Text)), 2).ToString();
                        //TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtConAccQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                    }

                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtAccptQty.Text))
                    {
                        AccQty = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccptQty.Text);

                        if (Convert.ToDouble(TxtConAccQty.Text) > AccQty)
                        {
                            MessageBox.Show("Conditional Accepted Qty Should not Greater Then Accepted Qty : Balance Accepted Qty is - '" + AccQty + "'", SW.strCompanyName);
                            TxtConAccQty.Text = Math.Round(AccQty, 2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Accepted Qty Should not Greater Then Inspection Qty", SW.strCompanyName);
                        TxtConAccQty.Clear();
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtConAccQty.Text) > Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Conditional Accepted Qty Should not Greater Then Inspection Qty :Inspection Qty is - '" + TxtInspQty.Text + "'", SW.strCompanyName);
                        TxtConAccQty.Text = TxtInspQty.Text;
                    }
                }
            }
        }

        private void TxtAccptQty_Validated(object sender, EventArgs e)
        {
            if (TxtAccptQty.Text != "")
            {
                digit();
                Double DeviationSum = 0;
                if (TxtConAccQty.Text != "")
                {
                    if (TxtAccptQty.Text != "")
                    {
                        if (Convert.ToDouble(TxtAccptQty.Text) > Convert.ToDouble(TxtConAccQty.Text))
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccptQty.Text) - Convert.ToDouble(TxtConAccQty.Text)), 2).ToString();
                            //TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text)), 2).ToString();
                        }
                        else
                        {
                            TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtConAccQty.Text) - Convert.ToDouble(TxtAccptQty.Text)), 2).ToString();
                            //TxtReturnParty.Text = Math.Round((Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtCondAcptQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
                        }
                    }

                    if (Convert.ToDouble(TxtInspQty.Text) >= Convert.ToDouble(TxtConAccQty.Text))
                    {
                        DeviationSum = Convert.ToDouble(TxtInspQty.Text) - Convert.ToDouble(TxtConAccQty.Text);

                        if (Convert.ToDouble(TxtAccptQty.Text) > DeviationSum)
                        {
                            MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty : Balance Issue Qty is - '" + DeviationSum + "'", SW.strCompanyName);
                            TxtAccptQty.Text = Math.Round(DeviationSum, 2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty", SW.strCompanyName);
                        TxtAccptQty.Clear();
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtAccptQty.Text) > Convert.ToDouble(TxtInspQty.Text))
                    {
                        MessageBox.Show("Accepted Qty Should not Greater Then Issue Qty :Issue Qty is - '" + TxtInspQty.Text + "'", SW.strCompanyName);
                        TxtAccptQty.Text = TxtInspQty.Text;
                    }
                }
            }
        }

        private void TxtScrab_Validated(object sender, EventArgs e)
        {
            if (TxtScrab.Text != "")
            {
                digit();
                Double Rework = 0;
                if (TxtRewQty.Text != "")
                {
                    if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtRewQty.Text))
                    {
                        Rework = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtRewQty.Text);
                        if (Convert.ToDouble(TxtScrab.Text) > Rework)
                        {
                            MessageBox.Show("Scrab Qty Should not Greater Then Rejection Qty : Balance Rejection Qty is - '" + Rework + "'", SW.strCompanyName);
                            TxtScrab.Text = Math.Round(Rework, 2).ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Scrab Party Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
                        TxtScrab.Text = "0";
                    }
                }
                else
                {
                    if (Convert.ToDouble(TxtScrab.Text) > Convert.ToDouble(TxtRejQty.Text))
                    {
                        MessageBox.Show("Scrab Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
                        TxtScrab.Text = TxtRejQty.Text;
                        TxtRewQty.Text = "0";
                    }
                }
            }
        }

        private void TxtRewQty_Validated(object sender, EventArgs e)
        {
            //if (TxtRewQty.Text != "")
            //{
            //    digit();
            //    Double ReturnParty = 0;
            //    if (TxtScrab.Text != "")
            //    {
            //        ReturnParty = Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtScrab.Text);
            //        if (Convert.ToDouble(TxtRejQty.Text) >= Convert.ToDouble(TxtRewQty.Text))
            //        {
            //            if (Convert.ToDouble(TxtRewQty.Text) > ReturnParty)
            //            {
            //                MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty : Rejection Qty is - '" + ReturnParty + "'", SW.strCompanyName);
            //                TxtRewQty.Text = Math.Round(ReturnParty, 2).ToString();
            //            }
            //        }
            //        else
            //        {
            //            MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty", SW.strCompanyName);
            //            TxtRewQty.Text = Math.Round(ReturnParty, 2).ToString();
            //        }
            //    }
            //    else
            //    {
            //        if (Convert.ToDouble(TxtRewQty.Text) > Convert.ToDouble(TxtRejQty.Text))
            //        {
            //            MessageBox.Show("Rework Qty Should not Greater Then Rejection Qty :Rejection Qty is - '" + TxtRejQty.Text + "'", SW.strCompanyName);
            //            TxtRewQty.Text = TxtRejQty.Text;
            //        }
            //        TxtScrab.Text = Math.Round((Convert.ToDouble(TxtRejQty.Text) - Convert.ToDouble(TxtRewQty.Text)), 2).ToString();
            //    }
            //}
        }

        //private void LoadReport()
        //{
        //    String com = TxtLocationCode.Text + TxtInspNo.Text + '/' + TxtAccYear.Text;
        //    RptOut = new ReportDocument();
        //    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
        //    String reportPath = String.Format("{0}" + "Reports\\SCRejQty.rpt", PathNew);
        //    RptOut.Load(reportPath);
        //    ConnectionInfo connectionInfo = new ConnectionInfo();
        //    connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
        //    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
        //    connectionInfo.UserID = SW.ini_USERID.Trim();
        //    connectionInfo.Password = SW.ini_PASSWORD.Trim();
        //    Tables tables = RptOut.Database.Tables;
        //    foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
        //    {
        //        TableLogOnInfo tableLogonInfo = table.LogOnInfo;
        //        tableLogonInfo.ConnectionInfo = connectionInfo;
        //        table.ApplyLogOnInfo(tableLogonInfo);
        //    }
        //    RptOut.Refresh();

        //    // string ToEmail = TxtEmail.Text;
        //    string ToEmail = " saravanan.p@mayaappliances.com";
        //    string FromEmail = "qa@mayaappliances.com";
        //    RptOut.RecordSelectionFormula = ("({Tbl_SCInspHD.InspNo} = '") + com + "')";
        //    MailMessage mail = new MailMessage();
        //    SmtpClient SmtpServer = new SmtpClient("smtp.mayaappliances.com");
        //    string Msg = "Dear" + " " + TxtSCName.Text + " " + Environment.NewLine + Environment.NewLine + "Kindly find attached Quality control report for the rejections against your supplies." + Environment.NewLine + "Kindly send us your corrective action report for the future supplies.";
        //    string Msg1 = Environment.NewLine + " Debit note for the rejected Quantity will be sent to you soon." + Environment.NewLine + "Kindly arrange to collect the rejected  material from our stores within 3 days from the date of receipt of this information.";
        //    string Msg2 = Environment.NewLine + "Otherwise we will send the material to your place on To pay basis.";

        //    string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "QA Team" + Environment.NewLine + "ISMART";

        //    mail = new MailMessage(FromEmail, ToEmail);
        //    mail.Subject = "QUALITY INSPECTION REPORT – INWARD";
        //    mail.Body = Msg + Msg1 + Msg2 + Environment.NewLine + Msg3;
        //    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + TxtInspNo.Text + ".pdf"));
        //    //   mail.CC.Add("saravanan.p@mayaappliances.com");
        //    mail.CC.Add("vamsi.g@swottech.in");
        //    SmtpServer.Port = 587;
        //    SmtpServer.Credentials = new System.Net.NetworkCredential("qa@mayaappliances.com", "Quality@123");
        //    SmtpServer.EnableSsl = false;
        //    SmtpServer.Send(mail);
        //    // mail.attachment.Dispose();
        //    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        //}



        private bool Holidays(DateTime startDate, DateTime endDate)
        {

            bool flag = true;
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            var testDate = startDate;
            switch (testDate.DayOfWeek)
            {

                case DayOfWeek.Sunday:
                    flag = false;
                    break;

                case DayOfWeek.Saturday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count = dt.Rows.Count;
                    if (count != 0)
                    {
                        flag = false;
                        return false;
                    }
                    dt1 = BL.Autolock("CheckNonworkSat", dt2, Convert.ToString(testDate), "");
                    int count2 = dt1.Rows.Count;
                    if (count2 != 0)
                    {
                        flag = false;
                        return false;
                    }

                    break;
                case DayOfWeek.Friday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count1 = dt.Rows.Count;
                    if (count1 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Thursday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count3 = dt.Rows.Count;
                    if (count3 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Wednesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count4 = dt.Rows.Count;
                    if (count4 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Tuesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count5 = dt.Rows.Count;
                    if (count5 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Monday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count6 = dt.Rows.Count;
                    if (count6 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
            }
            return flag;




        }



        private bool Check(string GrnNo)
        {
            bool Check = true;
            DateTime GrnDate;
            int totaldays = 0, totalhours = 0;
            string ProcessType = SW.SWGet_Name("ProcessType", "ViwFillPendingGRN", "SCGrnNo", GrnNo);
            if (ProcessType == "Warehouse")
            {
                GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_ProductionGrnHd", "ProductionGrnNo", GrnNo));
            }
            else
            {
                GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "SCGrnNo", GrnNo));
            }
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {
                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }
                }
            }
            return Check;
        }



        private bool RepeatedCheck(DateTime GrnDate)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            //DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "SCGrnNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {

                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }

                }




            }
            return Check;

        }



        private bool ChkInnerGridScrepQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {



                ItemCode = TxtPartCode.Text;
                Schqty = Convert.ToDouble(TxtScrab.Text);
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                SchDtQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData2.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                        intr += 1;
                    }
                }
                if (Schqty != SchDtQty)
                {
                    MessageBox.Show("Scrap Quantity and Inner Quantity Mismatch", SW.strCompanyName);
                    StrFlag = false;
                    goto End;
                }
                SchDtQty = 0;
                //}
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private bool ChkInnerGridRwQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {


                ItemCode = TxtRewQty.Text;
                Schqty = Convert.ToDouble(TxtRewQty.Text);
                StrFlag = true;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                SchDtQty = 0;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData1.Rows[inti]["InspNo"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text))
                    {
                        SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                        intr += 1;
                    }
                }
                if (Schqty != SchDtQty)
                {
                    MessageBox.Show("Rework Quantity and Inner Quantity Mismatch ", SW.strCompanyName);
                    StrFlag = false;
                    goto End;
                }
                SchDtQty = 0;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void TxtScrab_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtScrab.Text != "")
                {
                    if (Convert.ToDouble(TxtScrab.Text) > 0)
                    {
                        BtnRej.Enabled = true;
                    }
                    else
                    {
                        BtnRej.Enabled = false;
                        GrdReject.Rows.Clear();
                        DtData2.Rows.Clear();
                    }
                }
                else
                {
                    BtnRej.Enabled = false;
                    GrdReject.Rows.Clear();
                    DtData2.Rows.Clear();
                }
                if (TxtRejQty.Text == "0")
                {
                    DtData1.Rows.Clear();
                    GrdReject.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdRework.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtInspQty_Enter(object sender, EventArgs e)
        {
            TxtInspQty.SelectAll();
        }

        private void TxtAccptQty_Enter(object sender, EventArgs e)
        {
            TxtAccptQty.SelectAll();
        }

        private void TxtConAccQty_Enter(object sender, EventArgs e)
        {
            TxtConAccQty.SelectAll();
        }

        private void TxtRejQty_Enter(object sender, EventArgs e)
        {
            TxtRejQty.SelectAll();
        }

        private void TxtRewQty_Enter(object sender, EventArgs e)
        {
            TxtRewQty.SelectAll();
        }

        private void TxtScrab_Enter(object sender, EventArgs e)
        {
            TxtScrab.SelectAll();
        }

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = true;
            PnlUpload.BringToFront();
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                }
            }
        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert1.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert1.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                    }
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert2.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert2.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert2.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert2.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                    }
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert3.Text));
                }
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert3.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert3.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert3.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                    }
                }
            }
        }

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert4.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert4.Text));
                }
            }
        }

        private void BtnPreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert4.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert4.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert4.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert4.Text));
                    }
                }
            }
        }

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert5.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert5.Text));
                }
            }
        }

        private void BtnPreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtInspNo.Text) != "")
            {
                if (Convert.ToString(TxtCert5.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtCert5.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtCert5.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtCert5.Text));
                    }
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtCert1.Text != "")
            {
                String Path = Convert.ToString(TxtCert1.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-1");
                FileCopy(Path, item);
                TxtCert1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert2.Text != "")
            {
                String Path = Convert.ToString(TxtCert2.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-2");
                FileCopy(Path, item);
                TxtCert2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert3.Text != "")
            {
                String Path = Convert.ToString(TxtCert3.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-3");
                FileCopy(Path, item);
                TxtCert3.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert4.Text != "")
            {
                String Path = Convert.ToString(TxtCert4.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-4");
                FileCopy(Path, item);
                TxtCert4.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert5.Text != "")
            {
                String Path = Convert.ToString(TxtCert5.Text);
                string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-5");
                FileCopy(Path, item);
                TxtCert5.Text = Convert.ToString(UplodeFile);
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PnlUpload.Visible = false;
        }

        private void BtnUpCancel_Click(object sender, EventArgs e)
        {
            PnlUpload.Visible = false;
        }

        private void TxtPartCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtPartCode.Text != "")
            {
                BtnDrawUpload.Enabled = true;
            }
            else
            {
                BtnDrawUpload.Enabled = false;
            }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                 DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;
                                       string sourcePath = filepath;
                                       string targetPath = MdlAuto.IMAGEPATH;
                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;
                                       string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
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
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                               else
                               {
                                   if (Convert.ToString(filepath) != "")
                                   {
                                       //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                                       string sp = filepath;
                                       string[] sps;
                                       sps = sp.Split(".".ToCharArray());
                                       string fileName = Item;

                                       string sourcePath = filepath;
                                       string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\SCInspection";

                                       string sourceFile = System.IO.Path.Combine(sourcePath);
                                       UplodeFile = System.IO.Path.Combine(sourcePath);
                                       string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                       if (!System.IO.Directory.Exists(targetPath))
                                       {
                                           System.IO.Directory.CreateDirectory(targetPath);
                                       }
                                       UplodeFile = destFile;

                                       string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\SCInspection\\" + fileName + "." + sps.Last();
                                       string File = Path.GetFileName(ExsitFile);

                                       if (File == fileName + "." + sps.Last())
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
                                       System.IO.File.Copy(sourceFile, destFile, true);
                                   }
                               }
                           }
                           else
                           {
                               if (Convert.ToString(filepath) != "")
                               {
                                   //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                                   string sp = filepath;
                                   string[] sps;
                                   sps = sp.Split(".".ToCharArray());
                                   string fileName = Item;

                                   string sourcePath = filepath;
                                   string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\SCInspection";

                                   string sourceFile = System.IO.Path.Combine(sourcePath);
                                   UplodeFile = System.IO.Path.Combine(sourcePath);
                                   string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                                   if (!System.IO.Directory.Exists(targetPath))
                                   {
                                       System.IO.Directory.CreateDirectory(targetPath);
                                   }
                                   UplodeFile = destFile;

                                   string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\SCInspection\\" + fileName + "." + sps.Last();
                                   string File = Path.GetFileName(ExsitFile);

                                   if (File == fileName + "." + sps.Last())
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
                                   System.IO.File.Copy(sourceFile, destFile, true);
                               }
                           }
                
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void GrdSCInsp_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW.CopyAndPasteErrorHandle("", GrdSCInsp, e);
        }

        private void GrdRecp1_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdRecp1);
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            CodeGen();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
        }

        private void btnGet_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSearch.Text != "")
                {
                    AddPndGRNList();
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

        private void DtpHeat_ValueChanged(object sender, EventArgs e)
        {
            TxtHeatDate.Text = Convert.ToDateTime(DtpHeat.Text).ToString("dd/MM/yyyy");
        }

        private void TxtHeatDate_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(DtpHeat, label21, 0);
            label21.Visible = true;
        }

        private void TxtHeatDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtHeatDate);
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

        private void BtnCondCancel_Click(object sender, EventArgs e)
        {

        }

        private void BtnCondOk_Click(object sender, EventArgs e)
        {

        }

        private void BtnCondQtyReason_Click(object sender, EventArgs e)
        {
            if (float.Parse(TxtConAccQty.Text.Trim()) > 0)
             {
                 PnlCondAcptQty.Visible = true;
                 PnlCondAcptQty.BringToFront();
                 //GrdRecInsp.Visible = false;
                 //SW.SWTxtBoxVisibleFalse(this);
                 //SW.SWLabelVisibleFalse(this);
                 //BtnRejReason.Visible = false;
                 //LblDelRow.Visible = false;
                 //GrdRecInsp.Visible = false;
                 //DTP1.Visible = false;
                 //DTP2.Visible = false;
                 //DTP3.Visible = false;
                 //DTP4.Visible = false;
                 TxtCondQty.Text = TxtConAccQty.Text;
                 TxtCondGRNNo.Text = TxtGrnNo.Text;
                 TxtCondGRNDt.Text = TxtGrnDt.Text;
                 TxtCondInspNo.Text = TxtInspNo.Text;
                 TxtCondInspDt.Text = TxtInspDt.Text;
                 GrdCondReason.Rows[0].Cells[0].Selected = true;
                 GrdCondReason.CurrentCell = GrdCondReason.Rows[0].Cells[0];
             }
             if (DTCondAcptData.Rows.Count >= 1)
             {
                 FillCondAcptInnerGrid(DTCondAcptData, "DTCondAcptData");
             }
        }

        private void FillCondAcptInnerGrid(DataTable DataCondAcptTab, string st3)
        {
            try
            {
                if (TxtCondQty.Text != string.Empty)
                {
                    string str = null;
                    str = DataCondAcptTab.ToString();
                    if (st3 == "DTCondAcptData")
                    {
                        GrdCondReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataCondAcptTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DTCondAcptData.Rows[inti]["CondAcptINSPNO"].ToString() == TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdCondReason.Rows.Add();
                                GrdCondReason.Rows[intr].Cells[0].Value = DataCondAcptTab.Rows[inti]["CondAcptREASONCODE"].ToString();
                                GrdCondReason.Rows[intr].Cells[1].Value = SW.SWGet_Name("REASONName", "Tbl_Reason", "ReasonCode", Convert.ToString(GrdCondReason.Rows[intr].Cells[0].Value));
                                GrdCondReason.Rows[intr].Cells[2].Value = DataCondAcptTab.Rows[inti]["CondAcptQTY"].ToString();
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
        private void InnerCondAcptDataDel(DataTable DT4)
        {
            try
            {
                String INSPNO = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT4.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTCondAcptData.Rows[j - 1][0].ToString() == INSPNO))
                        {
                            DTCondAcptData.Rows.Remove(DTCondAcptData.Rows[j - 1]);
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
        private void BtnCondOk_Click_1(object sender, EventArgs e)
        {
             try
             {
             InnerCondAcptDataDel(DTCondAcptData);
                Double qty = Convert.ToDouble(TxtCondQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdCondReason.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdCondReason.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdCondReason.Rows[i].Cells[2].Value = 0.00;
                        GrdCondReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Condition Accepted Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdCondReason.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                    DRowCondAcpt = DTCondAcptData.NewRow();
                    DRowCondAcpt["CondAcptINSPNO"] = Convert.ToString(com);
                    DRowCondAcpt["CondAcptSLNO"] = Convert.ToInt32(i + 1);
                    DRowCondAcpt["CondAcptREASONCODE"] = Convert.ToString(GrdCondReason.Rows[i].Cells[0].Value);
                    DRowCondAcpt["CondAcptQTY"] = Convert.ToString(GrdCondReason.Rows[i].Cells[2].Value);
                    DTCondAcptData.Rows.Add(DRowCondAcpt);
                    DTCondAcptAllocate = DTCondAcptData;
                }

                PnlCondAcptQty.Visible = false;
                PnlCondAcptQty.SendToBack();

            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCondCancel_Click_1(object sender, EventArgs e)
        {
            PnlCondAcptQty.Visible = false;
            PnlCondAcptQty.SendToBack();
            GrdCondReason.Rows.Clear();
        }

        private void TxtConAccQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtConAccQty.Text != "")
            {
                if (Convert.ToDouble(TxtConAccQty.Text) > 0)
                {
                    BtnCondQtyReason.Enabled = true;
                }
                else
                {
                    BtnCondQtyReason.Enabled = false;
                    GrdCondReason.Rows.Clear();
                    DTCondAcptData.Rows.Clear();
                }
            }
            else
            {
                BtnCondQtyReason.Enabled = false;
                GrdCondReason.Rows.Clear();
                DTCondAcptData.Rows.Clear();
            }

        }

        private void GrdCondReason_CellMouseDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("CondAcptREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerAcptDataDelF2(DataTable DT3, String ReasonCode)
        {
            try
            {
                String VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT3.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DTAcptData.Rows[j - 1][0].ToString() == VntInspNo) && (DTAcptData.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DTAcptData.Rows.Remove(DTAcptData.Rows[j - 1]);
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
        private void GrdCondReason_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdAcceptReason, 0, 13);
            //    }
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        if (GrdAcceptReason.CurrentCell.ColumnIndex == 0)
            //        {
            //            Callsearch("REASON");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SUPPINSP");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //    if (e.KeyCode == Keys.F2)
            //    {
            //        String REASONCODE;
            //        REASONCODE = Convert.ToString(GrdAcceptReason.CurrentRow.Cells[0].Value);
            //        SW.STRowDelete(GrdAcceptReason);
            //        InnerAcptDataDelF2(DtData1, REASONCODE);
            //    }
            //    if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdAcceptReason.Rows.Insert(GrdAcceptReason.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdAcceptReason);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdCondReason_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdCondReason_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("CondAcptREASON");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCInsp");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCondReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = true;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF2.Visible = true;
                }
                else
                {
                    LblCondF2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdCondReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (GrdCondReason.CurrentCell.ColumnIndex == 0)
                {
                    LBLCondF1.Visible = false;
                }
                if (GrdCondReason.RowCount > 1)
                {
                    LblCondF3.Visible = true;
                }
                else
                {
                    LblCondF3.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
            if (GrdRecp1.Rows.Count > 1)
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {

            if (Convert.ToDouble(GrdRecp1.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }

        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdRecp1.Rows.Count > 1)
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
            DataTable dt = new DataTable();
            dt = BL.Inspselect("Fill1", "", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }
        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\SubConInspectionnew.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_SCInspHD.InspNo} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Subcontractor Inspection", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Subcontractor Inspection";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));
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
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }

        private void CmbToolFlowProcess_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

    }
}
