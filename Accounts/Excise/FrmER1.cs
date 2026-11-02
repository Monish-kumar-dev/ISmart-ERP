using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data.OleDb;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmER1 : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
     
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
       
        // String StrAction, StrPass, StrSql
     
        DataTable DtData = new DataTable();
        
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate = new DataTable();
        int _intIncNo;
        SqlCommand cmd;

        public FrmER1()
        {
            InitializeComponent();
        }

        private void FrmSCQuot_Load(object sender, EventArgs e)
        {
            try
            {

                FillGrid();
                SW.SWFormColor(this);
                SW.SWDatePicker(this);
                SW.SWGridColor(GrdDuty);
                SW.SWGridColor(GrdBill);
                SW.SWTxtLockedTrue(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNo(GrdBill);
                SW.SWRowHeaderNo(GrdDuty);
                TxtLocCode.Focus();
                CmbMon.Visible = true;
                CmbMon.Enabled = true;
                TxtLocCode.ReadOnly = false;
                TxtLocCode.Enabled = true;
                TxtLocName.Enabled = true;
                TxtAccYear.Enabled = true;
                TxtYear.Enabled = true;
                TxtDate.Enabled = true;
                TxtSLNo.Enabled = true;
                TxtSSlNo.Enabled = true;
                DTP1.Enabled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmSCQuot_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CodeGen()
        {
            if (TxtLocCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ER1Hd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                TxtSLNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }

        }

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillDetails()
        {
            try
            {
                DateTime FromDt, TODt;
                Double dCenvatAmt = 0, dCessAmt = 0, dShCessAmt = 0, dPlaCenvat = 0, dPlaCess = 0, dPlaSHCess = 0;
                if (CmbMon.Text != "")
                {
                    if (TxtYear.Text != "" && TxtYear.Text.Length == 4)
                    {
                        FromDt = Convert.ToDateTime("01/" + CmbMon.Text + "/" + TxtYear.Text);
                        if (CmbMon.Text != "DECEMBER")
                        {
                            TODt = (Convert.ToDateTime("01/" + (CmbMon.SelectedIndex + 2) + "/" + TxtYear.Text));
                            TODt = TODt.AddDays(-1);
                        }
                        else
                        {
                            TODt = Convert.ToDateTime("01/" + CmbMon.Items[0] + "/" + (Convert.ToDouble(TxtYear.Text) + 1));
                            TODt = TODt.AddDays(-1);
                        }
                        //DataTable dst = new DataTable();
                        //SqlConnection con1;
                        //con1 = SW.SwotConnection();
                        //con1.Open();
                        //SqlStr = "select TariffNo,Uom,SUM(Qty1) Qty,SUM(SuAmt) Amt from QryER where InvDt between '" + FromDt.ToString("yyyy/MM/dd") + "' and '" + TODt.ToString("yyyy/MM/dd") + "' Group by TariffNo,Uom";
                        //SqlCommand cmd = new SqlCommand(SqlStr, con1);
                        //SqlDataReader TheReader = cmd.ExecuteReader();
                        //int row = 0;
                        //if (TheReader.HasRows)
                        //{
                        //    GrdBill.Rows.Clear();

                        //    while (TheReader.Read())
                        //    {
                        DataTable Dt = new DataTable();
                        Dt = BL.SelectERI("FillData", "", Convert.ToString(FromDt), Convert.ToString(TODt));
                        int row = 0;
                        if (Dt.Rows.Count > 0)
                        {
                            GrdBill.Rows.Clear();
                            GrdBill1.Rows.Count = 1;
                            for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                            {
                                GrdBill.Rows.Add();
                                GrdBill.Rows[row].Cells[0].Value = Dt.Rows[i]["TariffName"].ToString();
                                //GrdBill.Rows[row].Cells[0].Value = SW.SWGet_Name("TariffName", "Tbl_Tariff", "TariffCode", Convert.ToString(GrdDuty.Rows[row].Cells[1].Value));
                                GrdBill.Rows[row].Cells[2].Value = Dt.Rows[i]["Uom"].ToString();
                                GrdBill.Rows[row].Cells[3].Value = Dt.Rows[i]["Rate"].ToString();
                                GrdBill.Rows[row].Cells[4].Value = Dt.Rows[i]["Qty"].ToString();
                                GrdBill.Rows[row].Cells[5].Value = Dt.Rows[i]["EDAmt"].ToString();
                                GrdBill.Rows[row].Cells[12].Value = Dt.Rows[i]["AssesableValue"].ToString();
                                GrdBill.Rows[row].Cells[6].Value = 12;
                                GrdBill.Rows[row].Cells[8].Value = 2;
                                GrdBill.Rows[row].Cells[10].Value = 1;
                                GrdBill.Rows[row].Cells[7].Value = Convert.ToDouble(GrdBill.Rows[row].Cells[6].Value) * Convert.ToDouble(GrdBill.Rows[row].Cells[5].Value) / 100;
                                GrdBill.Rows[row].Cells[9].Value = Convert.ToDouble(GrdBill.Rows[row].Cells[8].Value) * Convert.ToDouble(GrdBill.Rows[row].Cells[7].Value) / 100;
                                GrdBill.Rows[row].Cells[11].Value = Convert.ToDouble(GrdBill.Rows[row].Cells[10].Value) * Convert.ToDouble(GrdBill.Rows[row].Cells[7].Value) / 100;

                                GrdBill1.Rows.Add();


                                GrdBill1[GrdBill1.Rows.Count - 1, 0] = (Dt.Rows[i]["TariffName"]).ToString();
                                GrdBill1[GrdBill1.Rows.Count - 1, 2] = (Dt.Rows[i]["Uom"]).ToString();
                                GrdBill1[GrdBill1.Rows.Count - 1, 3] = (Dt.Rows[i]["Rate"]).ToString();
                                GrdBill1[GrdBill1.Rows.Count - 1, 4] = (Dt.Rows[i]["Qty"]).ToString();
                                GrdBill1[GrdBill1.Rows.Count - 1, 5] = (Dt.Rows[i]["EDAmt"]).ToString();
                                GrdBill1[GrdBill1.Rows.Count - 1, 6] = (Dt.Rows[i]["AssesableValue"]).ToString();
                                row += 1;
                            }

                            //TheReader.Close();
                        }
                        //con1.Close();

                        //con1 = SW.SwotConnection();
                        //con1.Open();
                        dCenvatAmt = 0; dCessAmt = 0; dShCessAmt = 0;
                        //SqlStr = "select Sum(BillEd) CenvatAmt,Sum(BillCess) CessAmt,Sum(BillShCess) ShCessAmt from Tbl_RG23ADt where RecedDate between '" + FromDt.ToString("yyyy/MM/dd") + "' and '" + TODt.ToString("yyyy/MM/dd") + "'";
                        //cmd = new SqlCommand(SqlStr, con1);
                        //TheReader = cmd.ExecuteReader();
                        Dt = BL.SelectERI("FillDetails1", TxtSLNo.Text, Convert.ToString(FromDt), Convert.ToString(TODt));
                        //int row = 0;
                        //while (TheReader.Read())
                        //{
                        if (Dt.Rows.Count > 0)
                        {

                            for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                            {
                                String CenvatAmt = "0", CessAmt = "0", ShCessAmt = "0";
                                if (Dt.Rows[i]["CenvatAmt"].ToString() == "" || Dt.Rows[i]["CenvatAmt"] == null)
                                {
                                    CenvatAmt = "0";
                                }
                                else
                                {
                                    CenvatAmt = Dt.Rows[i]["CenvatAmt"].ToString();
                                }
                                dCenvatAmt = dCenvatAmt + Convert.ToDouble(CenvatAmt);
                                if (Dt.Rows[i]["CessAmt"].ToString() == "" || Dt.Rows[i]["CessAmt"] == null)
                                {
                                    CessAmt = "0";
                                }
                                else
                                {
                                    CessAmt = Dt.Rows[i]["CessAmt"].ToString();
                                }
                                dCessAmt = dCessAmt + Convert.ToDouble(CessAmt);
                                if (Dt.Rows[i]["ShCessAmt"].ToString() == "" || Dt.Rows[i]["ShCessAmt"] == null)
                                {
                                    ShCessAmt = "0";
                                }
                                else
                                {
                                    ShCessAmt = Dt.Rows[i]["ShCessAmt"].ToString();
                                }
                                dShCessAmt = dShCessAmt + Convert.ToDouble(ShCessAmt);
                            }
                        }
                        //TheReader.Close();
                        //con1.Close();

                        //con1 = SW.SwotConnection();
                        //con1.Open();
                        //dCenvatAmt = 0; dCessAmt = 0; dShCessAmt = 0;
                        //SqlStr = "select Sum(BillEd) CenvatAmt,Sum(BillCess) CessAmt,Sum(BillShCess) ShCessAmt from Tbl_RG23CDt where RecedDate between '" + FromDt.ToString("yyyy/MM/dd") + "' and '" + TODt.ToString("yyyy/MM/dd") + "'";
                        //cmd = new SqlCommand(SqlStr, con1);
                        //TheReader = cmd.ExecuteReader();
                        //while (TheReader.Read())
                        //{
                        //    String CenvatAmt = "0", CessAmt = "0", ShCessAmt = "0";
                        //    if (TheReader["CenvatAmt"].ToString() == "" || TheReader["CenvatAmt"] == null)
                        //    {
                        //        CenvatAmt = "0";
                        //    }
                        //    else
                        //    {
                        //        CenvatAmt = TheReader["CenvatAmt"].ToString();
                        //    }
                        //    dCenvatAmt = dCenvatAmt + Convert.ToDouble(CenvatAmt);
                        //    if (TheReader["CessAmt"].ToString() == "" || TheReader["CessAmt"] == null)
                        //    {
                        //        CessAmt = "0";
                        //    }
                        //    else
                        //    {
                        //        CessAmt = TheReader["CessAmt"].ToString();
                        //    }
                        //    dCessAmt = dCessAmt + Convert.ToDouble(CessAmt);
                        //    if (TheReader["ShCessAmt"].ToString() == "" || TheReader["ShCessAmt"] == null)
                        //    {
                        //        ShCessAmt = "0";
                        //    }
                        //    else
                        //    {
                        //        ShCessAmt = TheReader["ShCessAmt"].ToString();
                        //    }
                        //    dShCessAmt = dShCessAmt + Convert.ToDouble(ShCessAmt);
                        //}
                        //TheReader.Close();
                        //con1.Close();

                        //con1 = SW.SwotConnection();
                        //con1.Open();
                        dCenvatAmt = 0; dCessAmt = 0; dShCessAmt = 0;
                        //SqlStr = "select Sum(EdAmt) as CenvatAmt,Sum(CessAmt) as CessAmt,sum(SHAmt) as ShCessAmt from Tbl_InvoiceHd where (InvoiceDate between '" + FromDt.ToString("yyyy/MM/dd") + "' and '" + TODt.ToString("yyyy/MM/dd") + "') and InvoiceNo in(Select InvoiceNo from ERInVPnd)";
                        //cmd = new SqlCommand(SqlStr, con1);
                        //TheReader = cmd.ExecuteReader();
                        // while (TheReader.Read())
                        //{
                        Dt = BL.SelectERI("FillDetails2", TxtSLNo.Text, Convert.ToString(FromDt), Convert.ToString(TODt));
                        if (Dt.Rows.Count > 0)
                        {

                            for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                            {
                                String CenvatAmt = "0", CessAmt = "0", ShCessAmt = "0";
                                if (Dt.Rows[i]["CenvatAmt"].ToString() == "" || Dt.Rows[i]["CenvatAmt"] == null)
                                {
                                    CenvatAmt = "0";
                                }
                                else
                                {
                                    CenvatAmt = Dt.Rows[i]["CenvatAmt"].ToString();
                                }
                                dPlaCenvat = Convert.ToDouble(CenvatAmt);
                                if (Dt.Rows[i]["CessAmt"].ToString() == "" || Dt.Rows[i]["CessAmt"] == null)
                                {
                                    CessAmt = "0";
                                }
                                else
                                {
                                    CessAmt = Dt.Rows[i]["CessAmt"].ToString();
                                }
                                dPlaCess = Convert.ToDouble(CessAmt);
                                if (Dt.Rows[i]["ShCessAmt"].ToString() == "" || Dt.Rows[i]["ShCessAmt"] == null)
                                {
                                    ShCessAmt = "0";
                                }
                                else
                                {
                                    ShCessAmt = Dt.Rows[i]["ShCessAmt"].ToString();
                                }
                                dPlaSHCess = Convert.ToDouble(ShCessAmt);
                            }
                        }
                        //TheReader.Close();
                        //con1.Close();

                        GrdDuty.Rows.Clear();
                        for (int i = 0; i < GrdBill.RowCount; i++)
                        {
                            if (i == 0)
                            {
                                GrdDuty.Rows.Add();
                                GrdDuty.Rows[i].Cells[0].Value = "CENVAT";
                                GrdDuty.Rows[i].Cells[1].Value = dCenvatAmt;
                                GrdDuty.Rows[i].Cells[2].Value = dPlaCenvat;
                            }
                            if (i == 1)
                            {
                                GrdDuty.Rows.Add();
                                GrdDuty.Rows[i].Cells[0].Value = "CESS";
                                GrdDuty.Rows[i].Cells[1].Value = dCessAmt;
                                GrdDuty.Rows[i].Cells[2].Value = dPlaCess;
                            }
                            if (i == 2)
                            {
                                GrdDuty.Rows.Add();
                                GrdDuty.Rows[i].Cells[0].Value = "SHCESS";
                                GrdDuty.Rows[i].Cells[1].Value = dShCessAmt;
                                GrdDuty.Rows[i].Cells[2].Value = dPlaSHCess;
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

        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocCode.Text + TxtSLNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SLNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("CETSH", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("QtyManufactured", typeof(string)));
            //DtData.Columns.Add(new DataColumn("QtyCleared", typeof(string)));
            //DtData.Columns.Add(new DataColumn("AssessableValue", typeof(string)));
            DtData.Columns.Add(new DataColumn("CenvatRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("CenvatPayable", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CessRate", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CessPayable", typeof(string)));
            //DtData.Columns.Add(new DataColumn("SHCessRate", typeof(string)));
            //DtData.Columns.Add(new DataColumn("SHCessPayable", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProvisionalAss", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["SLNo"] = Convert.ToString(com);
                DRow["ProductDescription"] = Convert.ToString(GrdBill.Rows[i].Cells[0].Value);
                DRow["CETSH"] = Convert.ToString(GrdBill.Rows[i].Cells[1].Value);
                DRow["UOM"] = Convert.ToString(GrdBill.Rows[i].Cells[2].Value);
                DRow["QtyManufactured"] = Convert.ToString(GrdBill.Rows[i].Cells[3].Value);
                //DRow["QtyCleared"] = Convert.ToString(GrdBill.Rows[i].Cells[4].Value);
               // DRow["AssessableValue"] = Convert.ToString(GrdBill.Rows[i].Cells[5].Value);
                DRow["CenvatRate"] = Convert.ToString(GrdBill.Rows[i].Cells[6].Value);
                DRow["CenvatPayable"] = Convert.ToString(GrdBill.Rows[i].Cells[7].Value);
                //DRow["CessRate"] = Convert.ToString(GrdBill.Rows[i].Cells[8].Value);
                //DRow["CessPayable"] = Convert.ToString(GrdBill.Rows[i].Cells[9].Value);
                //DRow["SHCessRate"] = Convert.ToString(GrdBill.Rows[i].Cells[10].Value);
                //DRow["SHCessPayable"] = Convert.ToString(GrdBill.Rows[i].Cells[11].Value);
                DRow["ProvisionalAss"] = Convert.ToString(GrdBill.Rows[i].Cells[12].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            DtData2.Columns.Add(new DataColumn("SLNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("DutyCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CreditAccount", typeof(string)));
            DtData2.Columns.Add(new DataColumn("AccountCurrent", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ChallanNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ChallanDt", typeof(string)));
            DtData2.Columns.Add(new DataColumn("BSRCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TotalDutyPaid", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));

            DataRow DRow2 = null;
            for (int i = 0; i < GrdDuty.RowCount - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["SLNo"] = Convert.ToString(com);
                DRow2["DutyCode"] = Convert.ToString(GrdDuty.Rows[i].Cells[0].Value);
                DRow2["CreditAccount"] = Convert.ToString(GrdDuty.Rows[i].Cells[1].Value);
                DRow2["AccountCurrent"] = Convert.ToString(GrdDuty.Rows[i].Cells[2].Value);
                DRow2["ChallanNo"] = Convert.ToString(GrdDuty.Rows[i].Cells[3].Value);
                DRow2["ChallanDt"] = Convert.ToDateTime(GrdDuty.Rows[i].Cells[4].Value).ToString("yyyy-MM-dd");
                DRow2["BSRCode"] = Convert.ToString(GrdDuty.Rows[i].Cells[5].Value);
                DRow2["TotalDutyPaid"] = Convert.ToString(GrdDuty.Rows[i].Cells[6].Value);
                DRow2["SINO"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
            }

            DtInsert = BL.ER1Details(com.ToString(), Convert.ToDateTime(TxtDate.Text).ToString("yyyy-MM-dd"), TxtAccYear.Text, CmbMon.Text, TxtYear.Text, TxtSLNo.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy-MM-dd")), Type, DtAllocate, DtData2, TxtLocCode.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                //MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdDuty.Rows.Clear();
                GrdBill.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocCode.Focus();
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
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SlNo":
                        SW.SWComSearch("select distinct SLNO,SLDate from Tbl_ER1Hd", "SlNo", "SLNO", "SLDate", this, "", "SL NO", "SL Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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


                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SlNo":
                        TxtSSlNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String PONo)
        {
            try
            {
                DataTable Dt = new DataTable();
                string SL = Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value);
                Dt = BL.SelectERI("SelectHd", SL, "", "");
                if (Dt.Rows.Count > 0)
                {
                    string[] no = SL.Split('/');

                    TxtSLNo.Text = no[0].Substring(no[0].Length - 5, 5);

                    if (Convert.ToString(Dt.Rows[0]["SLDate"]) == "")
                    {
                        TxtDate.Text = "";
                    }
                    else
                    {
                        TxtDate.Text = Convert.ToDateTime(Dt.Rows[0]["SLDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtYear.Text = Dt.Rows[0]["Year"].ToString();
                    //sCmbMon.Text = Dt.Rows[0]["Month"].ToString();
                    TxtAccYear.Text = Dt.Rows[0]["Accyear"].ToString();
                    TxtLocCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayBillDetails(String SLNO, String Type2)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectERI("SelectBill", SLNO, "", "");
            int row = 0;
            if (Dt.Rows.Count > 0)
            {
                GrdBill.Rows.Clear();
                for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                {
                    GrdBill.Rows.Add();
                    GrdBill.Rows[i].Cells[0].Value = Dt.Rows[i]["ProductDescription"].ToString();
                    GrdBill.Rows[i].Cells[1].Value = Dt.Rows[i]["CETSH"].ToString();
                    GrdBill.Rows[i].Cells[2].Value = Dt.Rows[i]["UOM"].ToString();
                    GrdBill.Rows[i].Cells[3].Value = Dt.Rows[i]["QtyManufactured"].ToString();
                    GrdBill.Rows[i].Cells[4].Value = Dt.Rows[i]["QtyCleared"].ToString();
                    GrdBill.Rows[i].Cells[5].Value = Dt.Rows[i]["AssessableValue"].ToString();
                    GrdBill.Rows[i].Cells[6].Value = Dt.Rows[i]["CenvatRate"].ToString();
                    GrdBill.Rows[i].Cells[7].Value = Dt.Rows[i]["CenvatPayable"].ToString();
                    GrdBill.Rows[i].Cells[8].Value = Dt.Rows[i]["CessRate"].ToString();
                    GrdBill.Rows[i].Cells[9].Value = Dt.Rows[i]["CessPayable"].ToString();
                    GrdBill.Rows[i].Cells[10].Value = Dt.Rows[i]["SHCessRate"].ToString();
                    GrdBill.Rows[i].Cells[11].Value = Dt.Rows[i]["SHCessPayable"].ToString();
                    GrdBill.Rows[i].Cells[12].Value = Dt.Rows[i]["ProvisionalAss"].ToString();

                    row += 1;
                }
            }
        }

        public void DisplayDutyDetails(String SLNO, String Type3)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectERI("SelectDuty", SLNO, "", "");
            int row = 0;
            if (Dt.Rows.Count > 0)
            {
                GrdDuty.Rows.Clear();
                for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                {
                    GrdDuty.Rows.Add();
                    GrdDuty.Rows[i].Cells[0].Value = Dt.Rows[i]["DutyCode"].ToString();
                    GrdDuty.Rows[i].Cells[1].Value = Dt.Rows[i]["CreditAccount"].ToString();
                    GrdDuty.Rows[i].Cells[2].Value = Dt.Rows[i]["AccountCurrent"].ToString();
                    GrdDuty.Rows[i].Cells[3].Value = Dt.Rows[i]["ChallanNo"].ToString();
                    GrdDuty.Rows[i].Cells[4].Value = Dt.Rows[i]["ChallanDt"].ToString();
                    GrdDuty.Rows[i].Cells[5].Value = Dt.Rows[i]["BSRCode"].ToString();
                    GrdDuty.Rows[i].Cells[6].Value = Dt.Rows[i]["TotalDutyPaid"].ToString();
                    row += 1;
                }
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

        private void FrmSCPO_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void FillGrid()
        {
            GrdSER1.Rows.Clear();
            GrdSER1.Rows.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.SelectERI("FillGrid", "", "", "");
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSER1.Rows.Add();
                    GrdSER1.Rows[i].Cells[0].Value = Dt.Rows[i]["SLNO"].ToString();
                    GrdSER1.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["SLDate"]).ToString("dd/MM/yyyy");
                    GrdSER1.Rows[i].Cells[2].Value = Dt.Rows[i]["Month"].ToString();
                }
            }
        }

        private void GrdSSc_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdSER1.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtSLNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        //TxtPurOrdNo.Text = sps[0];
                        //TxtAccYear.Text = no[1];
                        TxtSLNo.Text = Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value);
                        TxtDate.Text = Convert.ToString(GrdSER1.CurrentRow.Cells[1].Value);
                        CmbMon.Text = Convert.ToString(GrdSER1.CurrentRow.Cells[2].Value);
                        DisplayHeaderTable(Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value));
                        DisplayBillDetails(Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value), "SelectBill");
                        DisplayDutyDetails(Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value), "SelectDuty");
                        TbCtrlSCPO.SelectedTab = Add;
                        TxtSLNo.Focus();
                    }
                    else if (GrdSER1.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Delete";
                        TxtSLNo.Text = Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value);
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Subcontractor PO No", "Tbl_SCDcHd", "SubContPoNo", Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value), "", "", "Subcontractor DC"))
                        // {
                        //if (SW.ChkReverseData("This Subcontractor PO No", "Tbl_SubConPoSchHd", "PoNo", Convert.ToString(GrdSSc.CurrentRow.Cells[0].Value), "", "", "Subcontractor PO Schedule"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectERI("Delete",Convert.ToString(GrdSER1.CurrentRow.Cells[0].Value),"","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    //MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSlNo.Clear();
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        }
                        //}
                        //}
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSSlNo.Clear();
                FillGrid();
                TxtSSlNo.Focus();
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
                    if (SW.ChkRepeatData("Tbl_SCPOHd", "PONo", TxtSLNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                //if (SW.ValidateForm(this))
                //{
                    if (SW.SWGridValidate(GrdDuty))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Calculate()
        {
            Double _Qty, _Amount, EdAmt, CessAmt, SHCessAmt;

            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdBill.Rows[i].Cells[3].Value);
                _Amount = Convert.ToDouble(GrdBill.Rows[i].Cells[5].Value);

                EdAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[6].Value);
                CessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[8].Value);
                SHCessAmt = Convert.ToDouble(GrdBill.Rows[i].Cells[10].Value);

                GrdBill.Rows[i].Cells[7].Value = (EdAmt * _Amount) / 100;
                GrdBill.Rows[i].Cells[9].Value = (CessAmt * _Amount) / 100;
                GrdBill.Rows[i].Cells[11].Value = (SHCessAmt * _Amount) / 100;
            }

        }

        private void FrmSCPO_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdBill.Rows.Clear();
                    GrdDuty.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    TxtLocCode.Clear();
                    TxtLocName.Clear();
                    TxtSLNo.Clear();
                    TxtDate.Clear();
                    CmbMon.Text = "";
                    TxtAccYear.Clear();
                    TxtYear.Clear();
                    TxtSLNo.Focus();

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSER1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TbCtrlSCPO_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSCPO.SelectedTab.Text == "Edit")
                {

                    GrdBill.Rows.Clear();
                    GrdDuty.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        GrdBill.Rows.Clear();
                        GrdDuty.Rows.Clear();
                        SW.SWCntrlsClear(this);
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

        private void GrdSCPo_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDuty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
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
            
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServiceTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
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

        private void txtServiceTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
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

        private void txtServiceTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            
        }




        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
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
                    if (TxtDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDate.Text);
                        TxtDate.Clear();
                        TxtDate.Focus();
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtYear.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    SqlConnection con1 = SW.SwotConnection();
            //    con1.Open();
            //    String SqlStr = "select COUNT(*)from Tbl_ER1Hd where Month='" + CmbMon.Text + "' and Year='" + TxtYear.Text + "'";
            //    cmd = new SqlCommand(SqlStr, con1);
            //    int count = Convert.ToInt16(cmd.ExecuteScalar());
            //    con1.Close();
            //    if (count > 0)
            //    {
            //        MessageBox.Show("This Month already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        TxtYear.Clear();
            //    }
            //    else
            //    {
            //        FillDetails();
            //    }
            //}
        }

        private void GrdBill_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
              
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBill, 0, 13);
                }

                if (e.KeyCode == Keys.F2)
                {
                    if (GrdBill.RowCount > 1)
                    {
                        if (Convert.ToString(GrdBill.CurrentRow.Cells[0].Value) == "" || GrdBill.CurrentRow.Cells[0].Value == null)
                        {
                            SW.STRowDelete(GrdBill);
                        }
                    }
                }
                //if (e.KeyCode == Keys.F3)
                //{
                //    DataGridViewRow DataGrid = new DataGridViewRow();
                //    GrdBill.Rows.Insert(GrdBill.CurrentRow.Index, DataGrid);
                //}

                SW.SWRowHeaderNo(GrdBill);
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            if (Convert.ToString(GrdBill.CurrentRow.Cells[0].Value) == "" || GrdBill.CurrentRow.Cells[0].Value == null)
            {
                if (GrdBill.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            Calculate();

        }

        private void GrdSER1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSER1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBill);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDuty_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDuty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdBill.CurrentRow.Cells[0].Value) == "" || GrdBill.CurrentRow.Cells[0].Value == null)
                {
                    if (GrdBill.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                }
                Calculate();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                FillDetails();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDuty_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdDuty.CurrentRow.Cells[0].Value) == "" || GrdDuty.CurrentRow.Cells[0].Value == null)
            {
                if (GrdBill.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            //if (GrdDuty.CurrentCell.ColumnIndex == 1)
            //{
            for (int i = 0; i < GrdDuty.RowCount - 1; i++)
            {
                Double CreditAccount, AccountCre, TotalDutyPaid;
                CreditAccount = Convert.ToDouble(GrdDuty.Rows[i].Cells[1].Value);
                AccountCre = Convert.ToDouble(GrdDuty.Rows[i].Cells[2].Value);
                TotalDutyPaid = (CreditAccount + AccountCre);
                GrdDuty.Rows[i].Cells[6].Value = TotalDutyPaid.ToString();
            }
            //}

        }

        private void GrdDuty_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdDuty.CurrentRow.Cells[0].Value) == "" || GrdDuty.CurrentRow.Cells[0].Value == null)
            {
                if (GrdBill.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            for (int i = 0; i < GrdDuty.RowCount - 1; i++)
            {
                Double CreditAccount, AccountCre, TotalDutyPaid;
                CreditAccount = Convert.ToDouble(GrdDuty.Rows[i].Cells[1].Value);
                AccountCre = Convert.ToDouble(GrdDuty.Rows[i].Cells[2].Value);
                TotalDutyPaid = (CreditAccount + AccountCre);
                GrdDuty.Rows[i].Cells[6].Value = TotalDutyPaid.ToString();
            }

        }

        private void CmbMon_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SqlConnection con1 = SW.SwotConnection();
                con1.Open();
                String SqlStr = "select COUNT(*)from Tbl_ER1Hd where Month='" + CmbMon.Text + "' and Year='" + TxtYear.Text + "'";
                cmd = new SqlCommand(SqlStr, con1);
                int count = Convert.ToInt16(cmd.ExecuteScalar());
                con1.Close();
                if (count > 0)
                {
                    MessageBox.Show("This Month already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    CmbMon.SelectedIndex = -1;
                }
                else
                {
                    FillDetails();
                }
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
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

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
                //TxtSubContCode.Focus();
            }
        }

        private void TxtSSlNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SlNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SlNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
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

        private void TxtSSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SlNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ER1");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SqlConnection con1 = SW.SwotConnection();
                con1.Open();
                String SqlStr = "select COUNT(*)from Tbl_ER1Hd where Month='" + CmbMon.Text + "' and Year='" + TxtYear.Text + "'";
                cmd = new SqlCommand(SqlStr, con1);
                int count = Convert.ToInt16(cmd.ExecuteScalar());
                con1.Close();
                if (count > 0)
                {
                    MessageBox.Show("This Month already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    TxtYear.Clear();
                }
                else
                {
                    FillDetails();
                }
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdBill1 .SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
    }

}


    

