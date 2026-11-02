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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmDC : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        int Count = 0;            
        Blayer BL = new Blayer();
        int _intIncNo;
        int Incno;
        String StrAction, ErrorResult, StrSql;    
        Boolean ChkQtyFlag = true;       
        DataRow DRow4 = null;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllolcate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataSet dt = new DataSet();
        DataRow DRow1, DRow2, DRow3;       
       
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

        public FrmDC()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode1("Tbl_DcHd", "IncNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "LocCode", TxtLocationCode.Text);
                TxtDcNo.Text = "RM" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtDcDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                if (CboPoType.Text == "Service Order")
                {
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_DcHd where  PoType='Service Order' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' AND LocCode='" + TxtLocationCode.Text + "'  ", con);
                    SDA.Fill(DS, "Tbl_DcHd");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                        {
                            Incno = 1;
                        }
                        else
                        {
                            Incno = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                        }
                    }
                    TxtDcNo.Text = "L" + Convert.ToString(string.Format("{0:D5}", Incno));
                }
                else
                {
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_DcHd where  PoType<>'Service Order' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'AND LocCode='" + TxtLocationCode.Text + "' ", con);
                    SDA.Fill(DS, "Tbl_DcHd");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                        {
                            Incno = 1;
                        }
                        else
                        {
                            Incno = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                        }
                    }
                    TxtDcNo.Text = "RM" + Convert.ToString(string.Format("{0:D5}", Incno));
                }
            }
        }

        private void FrmDC_Load(object sender, EventArgs e)
        {
            try
            {
                TxtCustcode.Focus();
                CodeGen();
                SW.SWDatePicker(this);
                SW.SWRowHeaderNocomp(GrdDc);
                SW.SWRowHeaderNocomp(GrdType);
                SW.SWRowHeaderNocomp(GrdType);
                SW.SWRowHeaderNocomp(GrdDc);
                SW.SWGridColor(GrdPack);
                SW.SWRowHeaderNo(GrdPack);
                SW.SWGridColor(GrdBatch);
                SW.SWRowHeaderNo(GrdBatch);
                SW.SetFunctionalrights("Marketing", "Delivery Challan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CboPoType.Focus();
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                WaterMark();
                new FormBorderizer(this.Controls);

                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //FillGrid("FillGrid1");
                TxtDcDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                GrpJobCard.Visible = true;
                DtData1.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PONo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NoPack", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Pack", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData2.Columns.Add(new DataColumn("DCNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PONo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData2.Columns.Add(new DataColumn("CSMNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("Rowno", typeof(int)));

                DtData4 = new DataTable();
                DtData4.Columns.Add("CustDCNo", typeof(String));
                DtData4.Columns.Add("CustDCDate", typeof(String));


                DtData3 = new DataTable();
                DtData3.Columns.Add("JobCardNo", typeof(String));
                DtData3.Columns.Add("MGrnno", typeof(String));
                DtData3.Columns.Add("Mitemcode", typeof(String));
                DtData3.Columns.Add("FGItemCode", typeof(String));
                DtData3.Columns.Add("QTY", typeof(String));
                DtData3.Columns.Add("GrnNo", typeof(string));
                DtData3.Columns.Add("itemcode", typeof(string));
                DtData3.Columns.Add("CUSTDCNO", typeof(string));
                DtData3.Columns.Add("CUSTDCDATE", typeof(string));
                DtData5 = new DataTable();
                DtData5.Columns.Add("JobCardNo", typeof(String));
                DtData5.Columns.Add("MGrnno", typeof(String));
                DtData5.Columns.Add("Mitemcode", typeof(String));
                DtData5.Columns.Add("FGItemCode", typeof(String));
                DtData5.Columns.Add("QTY", typeof(String));
                DtData5.Columns.Add("GrnNo", typeof(string));
                DtData5.Columns.Add("itemcode", typeof(string));

                GrdDc.Cols[9].Editor = this.textBox1;
                GrdDc.Cols[11].Editor = this.textBox2;
                GrdDc.Cols[13].Editor = this.textBox3;
            }
            catch (Exception ex)
            {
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
                    _intIncNo = SW.SWGetMaxCode("Tbl_DcHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    TxtDcNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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

            String a = Convert.ToString(SW.STGenAccYear().ToString());
            String b = Convert.ToString(a.Substring(2, 3).ToString());
            String c = Convert.ToString(a.Substring(7, 2).ToString());


            string com = TxtDcNo.Text + "/" + Convert.ToString((b + c).ToString());
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DCNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CompoundType", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PONo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PoDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("EndBit", typeof(double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(string)));

            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                GrdDc[i + 1, 15] = Convert.ToString(com);
                DRow["DCNo"] = Convert.ToString(GrdDc[i + 1, 15]);
                DRow["CompoundType"] = Convert.ToString(GrdDc[i+1,1]);
                DRow["PlanNo"] = Convert.ToString(GrdDc[i+1,2]);
                DRow["PlanDate"] = Convert.ToString(GrdDc[i + 1, 3]);
                DRow["PONo"] = Convert.ToString(GrdDc[i + 1, 4]);
                DRow["PoDate"] = Convert.ToString(GrdDc[i + 1, 5]);
                DRow["PartCode"] = Convert.ToString(GrdDc[i + 1, 6]);
                DRow["PartName"] = Convert.ToString(GrdDc[i + 1, 7]);
                DRow["Qty"] = Convert.ToDouble(GrdDc[i + 1, 9]);
                DRow["UOM"] = Convert.ToString(GrdDc[i + 1, 10]);
                DRow["EndBit"] = Convert.ToDouble(GrdDc[i + 1, 11]);
                DRow["Remarks"] = Convert.ToString(GrdDc[i + 1, 13]);
                DRow["PoLineNo"] = Convert.ToString(GrdDc[i + 1, 14]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;

            String EndBit = "0";
            if (ChkEndBit.Checked == true)
            {
                EndBit = "1";
            }
            else
            {
                EndBit = "0";
            }

            String ChkResult;
            if (ChkNew1.Checked == true)
            {
                ChkResult = "1";
            }
            else
            {
                ChkResult = "0";
            }

            String IncNo1;
            if (CboPoType.Text == "Service Order")
            {
                IncNo1 = TxtDcNo.Text.Substring(1, 5);
            }
            else
            {
                IncNo1 = TxtDcNo.Text.Substring(0, 5);
            }
            DtAllolcate3 = DtData3;
            DtInsert = BL.Dc(com.ToString(), TxtDcDt.Text, IncNo1, TxtAccYear.Text, TxtCustcode.Text, TxtCustName.Text,
            CboPoType.Text, TxtVendorCode.Text, TxtCustDcNo.Text, TxtCustDcDt.Text, TxtFirNo.Text, TxtFirDt.Text, TxtF3No.Text, TxtF3Dt.Text,
            TxtHeatNo.Text, TxtDespatch.Text, TxtRrNo.Text, TxtSchTime.Text, TxtReqTime.Text, TxtDeliTime.Text, TxtSchDt.Text,
            TxtRemark.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),EndBit,
            CmbEndBitType.Text, Type, DtAllocate, DtAllocate1, DtAllocate2, TxtUnit.Text, TxtLocationCode.Text, DtAllolcate3, ChkResult, TxtReason.Text, txtCancelDt.Text,
            txtPoNo.Text, txtPoDate.Text, txtVehicleNo.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                GrdPack.Rows.Clear();
                GrdBatch.Rows.Clear();
                GrdDc.Rows.Count = 1;
                GrdMGrnno.Rows.Fixed = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Delivery Challan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CboPoType.Focus();
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                TxtDcDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                GrdDc.Rows.Count = 2;
                ChkNew1.Visible = false;
                //lblreason.Visible = false;
                //TxtReason.Visible = false;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void GrdDc_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
           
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
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is CheckBox)
                        ((CheckBox)ReadOblyFl).Visible = false;
                }
                //groupBox1.Visible = false;
                //groupBox2.Visible = false;
                //groupBox3.Visible = false;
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
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is CheckBox)
                        ((CheckBox)ReadOblyFl).Visible = false;
                }
                //groupBox1.Visible = true;
                //groupBox2.Visible = true;
                //groupBox3.Visible = true;
            }
        }

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                if (CboPoType.Text != "Scrap" || CboPoType.Text != "General" || CboPoType.Text != "Tool" || CboPoType.Text != "Trading" || CboPoType.Text != "Service")
                {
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
                }
                ChkInnerStockQty();
                TotalJobQty();
                double qty = Convert.ToDouble(GrdDc[SelectedRow,9]);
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
                    InnerDataDel1(DtData2);
                    InnerDataDel5(DtData3);
                    DataTable DT = new DataTable();
                    for (int i = 0; i < GrdBatch.RowCount - 1; i++)
                    {
                        string com = TxtDcNo.Text + "/" + TxtAccYear.Text;
                        DRow2 = DtData2.NewRow();
                        DRow2["DCNo"] = Convert.ToString(com);
                        DRow2["PlanNo"] = Convert.ToString(GrdDc[SelectedRow,2]);
                        DRow2["PONo"] = Convert.ToString(GrdDc[SelectedRow, 4]);
                        DRow2["PoLineNo"] = Convert.ToString(GrdDc[SelectedRow, 14]);
                        DRow2["PartCode"] = Convert.ToString(GrdDc[SelectedRow, 6]);
                        DRow2["JobCardNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[0].Value);
                        DRow2["Qty"] = Convert.ToString(GrdBatch.Rows[i].Cells[1].Value);
                        DRow2["CSMNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[2].Value);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DRow2["Rowno"] = Convert.ToInt32(GrdDc.Rows.Count.ToString());
                        //DtData2.Rows.Add(DRow2);
                        //DtAllocate2 = DtData2;

                        string JOBNo = Convert.ToString(GrdBatch.Rows[i].Cells[0].Value);
                        DT = BL.MGRNselectDC(JOBNo, Convert.ToString(GrdDc[SelectedRow, 6]), Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value), TxtLocationCode.Text, Convert.ToString(com), Convert.ToString(GrdBatch.Rows[i].Cells[2].Value));
                        foreach (DataRow dr in DT.Rows)
                        {
                            // if (/* some condition */)
                            DtData3.Rows.Add(dr.ItemArray);
                        }
                        // DRow2["GrnNo"] = DtData3.Rows[0]["GrnNo"].ToString();
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }

                    int row = DtData3.Rows.Count;

                    if (row > 0)
                    {
                        GrdMGrnno.Rows.Fixed = 1;
                        GrdMGrnno.DataSource = DtData3;
                        SW.SWRowHeaderNoComp(GrdMGrnno);
                        TxtMGrnno.Text = "";
                        TxtMItemCode.Text = "";
                        for (int i = 0; i < row + 1 - 1; i++)
                        {
                            if (TxtMGrnno.Text == DtData3.Rows[i]["GrnNo"].ToString())
                            {

                                TxtMGrnno.Text = DtData3.Rows[i]["GrnNo"].ToString();
                                TxtMItemCode.Text = DtData3.Rows[i]["Mitemcode"].ToString();
                            }
                            else
                            {
                                TxtMGrnno.Text = TxtMGrnno.Text.ToString() + DtData3.Rows[i]["GrnNo"].ToString();
                                TxtMItemCode.Text = TxtMItemCode.Text.ToString() + DtData3.Rows[i]["Mitemcode"].ToString();
                            }

                        }


                    }
                    //DtData4.Rows.Clear();
                    //DtAllocate4.Rows.Clear();
                    //for (int i = 0; i < DtData2.Rows.Count; i++)
                    //{
                    //    SqlConnection con;
                    //    con = SW.SwotConnection();
                    //    DataSet DS = new DataSet();
                    //    String StrSql = "Select CustomerDcNo,CustomerDcDate from ViwFindGRNDCNo where JobCardNo='" + DtData2.Rows[i]["JobCardNo"].ToString() + "' and PartCode='" + DtData2.Rows[i]["PartCode"].ToString() + "'";
                    //    SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                    //    SDA.Fill(DS, "ViwFindGRNDCNo");
                    //    if (DS.Tables[0].Rows.Count>0)
                    //    {
                    //        DRow4 = DtData4.NewRow();
                    //        DRow4["CustDCNo"] = Convert.ToString(DS.Tables[0].Rows[0]["CustomerDcNo"]);
                    //        DRow4["CustDCDate"] = Convert.ToDateTime(DS.Tables[0].Rows[0]["CustomerDcDate"]).ToString("dd/MM/yyyy");
                    //        DtData4.Rows.Add(DRow4);
                    //        DtAllocate4 = DtData4;
                    //    }
                    //}                   
                    String CustDCNo = "", CustDCDate = "";
                    for (int i = 0; i < DtData4.Rows.Count; i++)
                    {
                        if (CustDCNo == "")
                        {
                            CustDCNo = DtData4.Rows[i]["CustDCNo"].ToString();
                        }
                        else
                        {
                            CustDCNo = CustDCNo + "," + DtData4.Rows[i]["CustDCNo"].ToString();
                        }
                        if (CustDCDate == "")
                        {
                            CustDCDate = DtData4.Rows[i]["CustDCDate"].ToString();
                        }
                        else
                        {
                            CustDCDate = CustDCDate + "," + DtData4.Rows[i]["CustDCDate"].ToString();
                        }
                    }
                    //TxtCustDcNo.Text = SW.DuplicateFilter(CustDCNo).ToString();
                    //TxtCustDcDt.Text = SW.DuplicateFilter(CustDCDate).ToString();

                    GrpJobCard.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    //GrdDc.Visible = true;
                    //MainVisibleStatus("Enable", this);
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    lblhelp1.Visible = false;
                    ChkEndBit.Visible = true;
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with JobCard Quantity::" + qty, SW.strCompanyName);
                }
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InnerDataDel5(DataTable DT2)
        {
            try
            {
                int CurrentRow = GrdDc.Row;  
                string InvNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string DCNo = Convert.ToString(GrdDc[CurrentRow, 2]);
                        string PlanNo = Convert.ToString(GrdDc[CurrentRow, 4]);
                        string PONo = Convert.ToString(GrdDc[CurrentRow, 7]);
                        string PartCode = Convert.ToString(GrdDc[CurrentRow, 6]);
                       if (DtData3.Rows[j - 1]["FGItemCode"].ToString() == PartCode )
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
                        }
                        else if (DtData3.Rows[j - 1]["FGItemCode"].ToString() == "")
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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
        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                //GrdDc.Visible = true;
                //MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                lblhelp1.Visible = false;
                ChkEndBit.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                for (int i = 0; i < GrdPack.RowCount; i++)
                {
                    if (Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value) == 0.00)
                        {
                            MessageBox.Show("Packing / Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                TotalPackQty();
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdPack.RowCount - 1; i++)
                {
                    string com = TxtDcNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["DCNo"] = Convert.ToString(com);
                    DRow1["PlanNo"] = Convert.ToString(GrdDc[SelectedRow,2]);
                    DRow1["PONo"] = Convert.ToString(GrdDc[SelectedRow,4]);
                    DRow1["PartCode"] = Convert.ToString(GrdDc[SelectedRow, 6]);
                    DRow1["PoLineNo"] = Convert.ToString(GrdDc[SelectedRow, 14]);
                    DRow1["NoPack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value);
                    DRow1["Pack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                    DRow1["Qty"] = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = Convert.ToInt32(GrdDc.Rows.Count.ToString());
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                    TxtTotal.Visible = true;
                }
                Packing.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                //GrdDc.Visible = true;
                //MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                lblhelp1.Visible = false;
                ChkEndBit.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                Packing.SendToBack();
                /*GrdPack.Rows.Clear();
                GrdBatch.Rows.Clear();
                GrdDc.Rows.Count = 1;
                SW.SetFunctionalrights("Marketing", "Delivery Challan");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                TxtDcDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                SW.SWCntrlsClear(this);
                Packing.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                //GrdDc.Visible = true;
                //MainVisibleStatus("Enable", this);
                LblHelp.Visible = false;
                LblDate.Visible = false;
                lblhelp1.Visible = false;
                ChkEndBit.Visible = true;
                GrdDc.Rows.Count = 2;
                TxtCustcode.Focus();*/
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillInnerGrid1(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(GrdDc[SelectedRow, 4])))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdBatch.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["DCNo"].ToString() == TxtDcNo.Text + "/" + TxtAccYear.Text.Trim()) & 
                                (DtData2.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GrdDc[SelectedRow,2])) & 
                                (DtData2.Rows[inti]["PONo"].ToString() == Convert.ToString(GrdDc[SelectedRow,4]) &
                                (DtData2.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdDc[SelectedRow, 6])) & (DtData2.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(GrdDc[SelectedRow, 14]))))
                            {
                                GrdBatch.Rows.Add();
                                GrdBatch.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdBatch.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdBatch.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["CSMNo"].ToString();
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

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(GrdDc[SelectedRow, 4])))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdPack.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["DCNo"].ToString() == TxtDcNo.Text + "/" + TxtAccYear.Text.Trim()) & 
                                (DtData1.Rows[inti]["PlanNo"].ToString() == Convert.ToString(GrdDc[SelectedRow,2])) & 
                                (DtData1.Rows[inti]["PONo"].ToString() == Convert.ToString(GrdDc[SelectedRow,4]) &
                                (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdDc[SelectedRow, 6])) & (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(GrdDc[SelectedRow, 14]))))
                            {
                                GrdPack.Rows.Add();
                                GrdPack.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["NoPack"].ToString();
                                GrdPack.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Pack"].ToString();
                                GrdPack.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                string DCNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PlanNo = Convert.ToString(GrdDc[SelectedRow,2]);
                        string PONo = Convert.ToString(GrdDc[SelectedRow, 4]);
                        string PartCode = Convert.ToString(GrdDc[SelectedRow, 6]);
                        string PoLineNo = Convert.ToString(GrdDc[SelectedRow, 14]);
                        if ((DtData1.Rows[j - 1]["DCNo"].ToString() == DCNo & DtData1.Rows[j - 1]["PlanNo"].ToString() ==
                            PlanNo & DtData1.Rows[j - 1]["PONo"].ToString() == PONo & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode & DtData1.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo))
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

        private void InnerDataDelF2(DataTable DT1, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData1.Rows[j - 1]["PlanNo"].ToString() == PlanNo))
                            && (DtData1.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData1.Rows[j - 1]["PONo"].ToString() == PONo))
                            && (DtData1.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode)))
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
        private void InnerDataMGrnDelF2(DataTable DT1, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                         if (DtData3.Rows[j - 1]["FGItemCode"].ToString() == PartCode )
                         {
                             DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                string DCNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PlanNo = Convert.ToString(GrdDc[SelectedRow, 2]);
                        string PONo = Convert.ToString(GrdDc[SelectedRow, 4]);
                        string PartCode = Convert.ToString(GrdDc[SelectedRow, 6]);
                        string PoLineNo = Convert.ToString(GrdDc[SelectedRow, 14]);
                        if ((DtData2.Rows[j - 1]["DCNo"].ToString() == DCNo & DtData2.Rows[j - 1]["PlanNo"].ToString() == PlanNo
                            & DtData2.Rows[j - 1]["PONo"].ToString() == PONo & DtData2.Rows[j - 1]["PartCode"].ToString() == PartCode
                            & DtData2.Rows[j - 1]["PoLineNo"].ToString() == PoLineNo))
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

        private void InnerDataDeleteF2(DataTable DT2, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtDcNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData2.Rows[j - 1]["PONo"].ToString() == PONo)) &&
                            (DtData2.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData2.Rows[j - 1]["PlanNo"].ToString() == PlanNo)) &&
                            (DtData2.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData2.Rows[j - 1]["PartCode"].ToString() == PartCode)))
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
          
        public void Callsearch(string _strOpt)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                switch (_strOpt)
                {
                       
                    case "Customer":
                        SW.SWComSearch("MarketingCallsearch", "DCCUST", "Customer", "","", "", "", "", "", "", "", "");
                        break;
                    case "CustPo":
                        SW.SWComSearch("MarketingCallsearch", "DCCUSTPO", "CustPo", TxtCustcode.Text, CboPoType.Text, SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "");
                       // SW.SWComSearch("MarketingCallsearch", "DCCUSTPO", "CustPo", TxtCustcode.Text, CboPoType.Text, "", "", "", "", "", "", "");
                        break;

                    case "Jobcard":
                        if (ChkEndBit.Checked == false)
                        {
                            SW.SWComSearch("MarketingCallsearch", "DCJOBCARD", "Jobcard", Convert.ToString(GrdDc[SelectedRow, 6]), Convert.ToString(GrdDc[SelectedRow, 2]), "", "", "", "", "", "", "");
                        }
                        break;

                    //case "Jobcard":
                    //    if (ChkEndBit.Checked == false)
                    //    {
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.PartNo,a.FIRNo,a.Qty from Tbl_FinalStock a,Tbl_DespatchPlanDt c  where a.PartNo='" + Convert.ToString(GrdDc.CurrentRow.Cells[5].Value) + "'  and c.PlanNo='" + Convert.ToString(GrdDc.CurrentRow.Cells[1].Value) + "' and a.Qty>0", "Jobcard", "a.JobCardNo", "a.PartNo", this, "where", "JobCard No", "Part No", "Desc", "a.FIRNo", "Final Insp No", "a.Qty", "Quantity", "", "", "", "", "", "", "", 0, "");
                    //    }
                    ////    else
                    ////    {
                    ////        if (CmbEndBitType.Text == "Material")
                    ////        {
                    ////            SW.SWComSearch("select distinct b.JobCardNo,a.MaterialCode,a.MaterialName,a.Qty from ViwDcEndBitJob a,Tbl_JobCard b where a.JobCardNo=b.JobCardNo and a.CustomerCode=b.CustomerCode and a.CustomerCode='" + TxtCustcode.Text + "' and a.MaterialCode='" + Convert.ToString(GrdDc.CurrentRow.Cells[5].Value) + "'", "Jobcard", "b.JobCardNo", "a.MaterialCode", this, "where", "JobCard No", "Part No", "Desc", "a.MaterialName", "Part Name", "a.Qty", "Quantity", "", "", "", "", "", "", "", 0, "");
                    ////        }
                    ////        else if (CmbEndBitType.Text == "Part")
                    ////        {
                    ////            SW.SWComSearch("select distinct a.JobCardNo,a.PartNo,a.PartName,a.Qty from ViwDcEndBitJobPart a where a.CustomerCode='" + TxtCustcode.Text + "' and a.PartNo='" + Convert.ToString(GrdDc.CurrentRow.Cells[5].Value) + "'", "Jobcard", "a.JobCardNo", "a.PartNo", this, "where", "JobCard No", "Part No", "Desc", "a.PartName", "Part Name", "a.Qty", "Quantity", "", "", "", "", "", "", "", 0, "");
                    ////        }
                    ////    }
                    ////    break;

                    //case "Material":
                    //    if (CmbEndBitType.Text == "Material")
                    //    {
                    //        SW.SWComSearch("select A.MaterialCode,A.MaterialName,A.Qty,A.Uom from ViwDcEndBit A where A.CustomerCode='" + TxtCustcode.Text + "'", "Material", "A.MaterialCode", "A.MaterialName", this, "where", "Material Code", "Material Name", "Desc", "A.Qty", "Qty", "A.UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (CmbEndBitType.Text == "Part")
                    //    {
                    //        SW.SWComSearch("select A.PartNo,A.PartName,A.Qty,A.UOM from ViwDcEndBitPart A Where A.CustomerCode='" + TxtCustcode.Text + "'", "Material", "A.PartNo", "A.PartName", this, "where", "Part Code", "Part Name", "Desc", "A.Qty", "Qty", "A.UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    //case "RMStock":
                    //    if (CboPoType.Text == "RMSales")
                    //    {
                    //        SW.SWComSearch("Select MaterialCode,MaterialName,Quantity,UOM from Tbl_GrnMatStock where Quantity>0", "RMStock", "MaterialCode", "MaterialName", this, "where", "Material Code", "Material Name", "Asc", "Quantity", "Quantity", "UOM", "UOM", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    //case "PurchaseRet":
                    //    if (CboPoType.Text == "Purchase Return")
                    //    {
                    //        SW.SWComSearch("Select ItemCode,ItemName,RejQty from ViwRejQtyPnd where SuppCode='" + TxtCustcode.Text + "'", "PurchaseRet", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "RejQty", "Qty", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    //case "Supplier":
                    //    if (CboPoType.Text == "Purchase Return")
                    //    {
                    //        SW.SWComSearch("select distinct a.SupplierCode,a.SupplierName from Tbl_SupMat a,Tbl_SupplierHd b where a.SupplierCode=b.SuppCode", "Supplier", "a.SupplierCode", "a.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "Scrap":
                        if (CboPoType.Text == "Scrap")
                        {
                            //SW.SWComSearch("select Distinct PartCode,PartName from  Tbl_CustPart where CustomerCode='" + TxtCustcode.Text + "'", "Scrap", "PartCode", "PartName", this, "where", "Part No", "Part Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("MarketingCallsearch", "ScrapPart", "ScrapPart", CboPoType.Text, TxtCustcode.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    //case "UOM":
                    //    SW.SWComSearch("select Distinct UOMCode,UOMName from  Tbl_UOM", "UOM", "UOMCode", "UOMName", this, "", "UOM Code", "UOM Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");                        
                    //    break;
                    case "General":
                        if (CboPoType.Text == "General")
                        {
                           
                            SW.SWComSearch("MarketingCallsearch", "GeneralPart", "GeneralPart", CboPoType.Text, TxtCustcode.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    case "Service":
                        if (CboPoType.Text == "Service")
                        {

                            SW.SWComSearch("MarketingCallsearch", "ServicePart", "ServicePart", CboPoType.Text, TxtCustcode.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    case "Trading":
                        if (CboPoType.Text == "Trading")
                        {

                            SW.SWComSearch("MarketingCallsearch", "TradingPart", "TradingPart", CboPoType.Text, TxtCustcode.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    case "Tool":
                        if (CboPoType.Text == "Tool")
                        {

                            SW.SWComSearch("MarketingCallsearch", "ToolPart", "ToolPart", CboPoType.Text, TxtCustcode.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "DCFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "DCFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSDcNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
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
                int SelectedRow = GrdDc.Row;
                if (e.KeyCode == Keys.F2)
                {
                    String PartCode, PoNo, PlanNo;
                    PlanNo = Convert.ToString(GrdDc[SelectedRow, 2]);
                    PoNo = Convert.ToString(GrdDc[SelectedRow, 4]);
                    PartCode = Convert.ToString(GrdDc[SelectedRow, 6]);
                    SW.STRowDelete(GrdPack);
                    InnerDataDelF2(DtData1, PartCode, PoNo, PlanNo);
                }
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    int SelectedRow = GrdDc.Row;
                    String PartCode, PoNo, PlanNo;
                    PlanNo = Convert.ToString(GrdDc[SelectedRow, 2]);
                    PoNo = Convert.ToString(GrdDc[SelectedRow, 4]);
                    PartCode = Convert.ToString(GrdDc[SelectedRow, 6]);
                    SW.STRowDelete(GrdBatch);
                    InnerDataDeleteF2(DtData2, PartCode, PoNo, PlanNo);
                }
                SW.SWRowHeaderNo(GrdBatch);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String DCNo)
        {
            try
            {                              
                DataSet DS = new DataSet();
                DS = BL.Dcselect(DCNo, "SelectDt","","","","","","");                
                int row = DS.Tables[0].Rows.Count;
                if (row>0)
                {
                    for(int i=0;i<row;i++)
                    {
                        GrdDc.Rows.Add();
                        GrdDc[i + 1, 1] = DS.Tables[0].Rows[i]["CompoundType"].ToString();
                        GrdDc[i + 1, 2] = DS.Tables[0].Rows[i]["PlanNo"].ToString();
                        String Plandt;
                        Plandt = Convert.ToString(DS.Tables[0].Rows[i]["PlanDate"].ToString());
                        if (Plandt.ToString() == "")
                        {
                            GrdDc[i + 1, 3] = "";
                        }
                        else
                        {
                            GrdDc[i + 1, 3] = Convert.ToDateTime(Plandt).ToString("dd/MM/yyyy");
                        }
                        GrdDc[i + 1, 4] = DS.Tables[0].Rows[i]["PONo"].ToString();
                        String dt;
                        dt = Convert.ToString(DS.Tables[0].Rows[i]["PoDate"].ToString());
                        if (dt.ToString() == "")
                        {
                            GrdDc[i + 1, 5] = "";
                        }
                        else
                        {
                            GrdDc[i + 1, 5] = Convert.ToDateTime(dt).ToString("dd/MM/yyyy");
                        }
                        GrdDc[i + 1, 6] = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GrdDc[i + 1, 7] = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GrdDc[i + 1, 9] = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GrdDc[i + 1, 10] = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdDc[i + 1, 11] = DS.Tables[0].Rows[i]["EndBit"].ToString();
                        GrdDc[i + 1,13] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdDc[i + 1, 14] = DS.Tables[0].Rows[i]["PoLineNo"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdDc);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String DCNo)
        {
            try
            {                               
                DataSet DS = new DataSet();
                DS = BL.Dcselect(DCNo, "SelectHd","","","","","","");
                if(DS.Tables[0].Rows.Count>0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DCDt"]) == "")
                    {
                        TxtDcDt.Text = "";
                    }
                    else
                    {
                        TxtDcDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["DCDt"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustcode.Text = DS.Tables[0].Rows[0]["CustCode"].ToString();
                    TxtCustName.Text = DS.Tables[0].Rows[0]["CustName"].ToString();
                    CboPoType.Text = DS.Tables[0].Rows[0]["PoType"].ToString();
                    TxtVendorCode.Text = DS.Tables[0].Rows[0]["VendorCode"].ToString();
                    TxtCustDcNo.Text = DS.Tables[0].Rows[0]["CustDcNo"].ToString();
                    TxtCustDcDt.Text = DS.Tables[0].Rows[0]["CustDcDate"].ToString();
                    TxtFirNo.Text = DS.Tables[0].Rows[0]["FirNo"].ToString();
                    TxtFirDt.Text = DS.Tables[0].Rows[0]["FirDate"].ToString();
                    TxtF3No.Text = DS.Tables[0].Rows[0]["F3No"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["F3Date"]) == "")
                    {
                        TxtF3Dt.Text = "";
                    }
                    else
                    {
                        TxtF3Dt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["F3Date"]).ToString("dd/MM/yyyy"));
                    }
                    TxtHeatNo.Text = DS.Tables[0].Rows[0]["HeatNo"].ToString();
                    TxtDespatch.Text = DS.Tables[0].Rows[0]["Despatch"].ToString();
                    TxtRrNo.Text = DS.Tables[0].Rows[0]["RrNo"].ToString();
                    TxtSchTime.Text = DS.Tables[0].Rows[0]["ScheduleTime"].ToString();
                    TxtReqTime.Text = DS.Tables[0].Rows[0]["RequiredTime"].ToString();
                    TxtDeliTime.Text = DS.Tables[0].Rows[0]["DeliveryTime"].ToString();
                    CmbEndBitType.Text = DS.Tables[0].Rows[0]["EndBitType"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDt.Text = "";
                    }
                    else
                    {
                        TxtSchDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtRemark.Text = DS.Tables[0].Rows[0]["Remark"].ToString();
                    if (DS.Tables[0].Rows[0]["EndBit"].ToString() == "1")
                    {
                        ChkEndBit.Checked = true;
                    }
                    else
                    {
                        ChkEndBit.Checked = false;
                    }
                    TxtUnit.Text = DS.Tables[0].Rows[0]["Unit"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocCode"].ToString();
                    if (DS.Tables[0].Rows[0]["ChkResult"].ToString() == "1")
                    {
                        ChkNew1.Checked = true;
                        ChkNew1.Enabled = false;
                    }
                    else
                    {
                        ChkEndBit.Checked = false;
                        ChkNew1.Enabled = true;
                    }
                    TxtReason.Text = DS.Tables[0].Rows[0]["ReasonName"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[0]["CancelDate"]) == "")
                    {
                        txtCancelDt.Text = "";
                    }
                    else
                    {
                        txtCancelDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["CancelDate"]).ToString("dd/MM/yyyy"));
                    }
                    //txtCancelDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["CancelDate"]).ToString("dd/MM/yyyy");
                    txtVehicleNo.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    txtPoNo.Text = DS.Tables[0].Rows[0]["PoNo"].ToString();
                    txtPoDate.Text = DS.Tables[0].Rows[0]["PoDate"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPack(String DCNo, String Type)
        {
            try
            {
                Type = "SelectPack";
                string com = TxtLocationCode.Text + "/" + TxtDcNo.Text + "/" + TxtAccYear.Text;
                DtData1 = BL.DeleteDc(com, Type,"","","","","","");
                FillInnerGrid(DtData1, "DtData1");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayMGrnno(String FlagType, string Type)
        {
            try
            {
                Type = "SelectMGRNNO";
                string com = TxtLocationCode.Text + "/" + TxtDcNo.Text + "/" + TxtAccYear.Text;
                DtData3 = BL.DeleteDc(com, Type, "", "", "", "", "", "");

                //DtData3 = BL.FinalInspSelect(FlagType, InspNo, "", "", "", 0, "", "", "", "");
                GrdMGrnno.Rows.Fixed = 1;
                GrdMGrnno.DataSource = DtData3;
                SW.SWRowHeaderNoComp(GrdMGrnno);

                int row = DtData3.Rows.Count;

                if (row > 0)
                {
                    GrdMGrnno.Rows.Fixed = 1;
                    GrdMGrnno.DataSource = DtData3;
                    SW.SWRowHeaderNoComp(GrdMGrnno);

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayJobCard(String DCNo, String Type)
        {
            try
            {
                Type = "SelectJobCard";
                String com1 = TxtLocationCode.Text + "/" + TxtDcNo.Text + "/" + TxtAccYear.Text;
                DtData2 = BL.DeleteDc(com1, Type,"","","","","","");
                FillInnerGrid1(DtData2, "DtData2");
                QuantityCal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "DeliveryChallan":
                        TxtSDcNo.Text  = FrmViewNew.listvar;                      
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtCustcode.Focus();
                        break;

                    case "Customer":
                        TxtCustcode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtVendorCode.Text = SW.SWGet_Name("VendorCode", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);                      
                        CboPoType.Focus();
                        break;

                    case "CustPo":
                        int RowCount = GrdDc.Rows.Count;
                        if (SW.SWFlexGridCheckReaptedFour(GrdDc, FrmViewNew.listvar, 2, FrmViewNew.ListSubVar, 4, FrmViewNew.ListSubVar2,6, FrmViewNew.ListSubVar7, 14))
                            {
                                RowCount = GrdDc.Rows.Count;
                             
                                GrdDc[RowCount - 1, 2] = FrmViewNew.listvar;
                                GrdDc[RowCount - 1, 3] = (Convert.ToDateTime(SW.SWGet_Name("PlanDate", "Tbl_DespatchPlanHd", "PlanNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy"));
                                GrdDc[RowCount - 1, 4] = FrmViewNew.ListSubVar;
                                GrdDc[RowCount - 1, 5] = (Convert.ToDateTime(FrmViewNew.ListSubVar1).ToString("dd/MM/yyyy"));
                                GrdDc[RowCount - 1, 6] = FrmViewNew.ListSubVar2;
                                GrdDc[RowCount - 1, 7] = FrmViewNew.ListSubVar3;
                                GrdDc[RowCount - 1, 9] = FrmViewNew.ListSubVar4;
                                GrdDc[RowCount - 1, 10] = FrmViewNew.ListSubVar5;
                                GrdDc[RowCount - 1, 14] = FrmViewNew.ListSubVar7;
                                txtPoNo.Text = SW.SWGet_Name("CustomerOrderNo", "Tbl_DespatchPlanDT", "PlanNo", FrmViewNew.listvar);
                                txtPoDate.Text = SW.SWGet_Name("CustomerOrderDate", "Tbl_DespatchPlanDT", "PlanNo", FrmViewNew.listvar);
                              
                            }
                            else
                            {
                                MessageBox.Show("This PO No and Part No are Already Exist", SW.strCompanyName);
                     
                        }
                        break;

                    case "UOM":                         
                            RowCount = GrdDc.RowSel;
                            GrdDc[RowCount,10] = FrmViewNew.listvar;
                        break;
                    case "Jobcard":
                        if (SW.SWGridCheckReaptedTwo(GrdBatch, FrmViewNew.listvar,FrmViewNew.ListSubVar1,0,2))
                        {
                            GrdBatch.Rows.Add();
                            RowCount = GrdBatch.RowCount;
                            GrdBatch.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdBatch.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar2;
                            GrdBatch.Rows[RowCount - 2].Cells[2].Value = FrmViewNew.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This JobCard No is Already Exist");
                        }
                        break;
                    case "Material":
                            RowCount = GrdDc.RowSel;
                            if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 6))
                            {
                               
                                GrdDc[RowCount,6] = FrmViewNew.listvar;
                                GrdDc[RowCount,7] = FrmViewNew.ListSubVar;
                                GrdDc[RowCount,9]= FrmViewNew.ListSubVar1;
                                GrdDc[RowCount,10] = FrmViewNew.ListSubVar2;
                                GrdDc.Col = 9;
                            }
                            else
                            {
                                MessageBox.Show("This Part No are Already Exist", SW.strCompanyName);
                            }
                        break;

                    case "RMStock":
                            RowCount = GrdDc.RowSel;
                            if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 6))
                            {
                                GrdDc[RowCount,6] = FrmViewNew.listvar;
                                GrdDc[RowCount,7] = FrmViewNew.ListSubVar;
                                GrdDc[RowCount,9]= FrmViewNew.ListSubVar1;
                                GrdDc[RowCount,10] = FrmViewNew.ListSubVar2;
                                GrdDc.Col = 9;
                            }
                            else
                            {
                                MessageBox.Show("This Part No are Already Exist", SW.strCompanyName);
                            }
                        break;

                    case "Supplier":
                        TxtCustcode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtCustDcNo.Focus();
                        break;

                    case "PurchaseRet":
                                RowCount = GrdDc.RowSel;
                               if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 6))
                               {
                                   GrdDc[RowCount,6] = FrmViewNew.listvar;
                                   GrdDc[RowCount,7]= FrmViewNew.ListSubVar;
                                   GrdDc[RowCount,9] = FrmViewNew.ListSubVar1;
                                   GrdDc[RowCount,10] = SW.SWGet_Name("UOM", "TBL_SUPPINSPHD", "ItemCode", FrmViewNew.listvar);
                               }
                               else
                               {
                                   MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                               }  
                        break;

                    case "Scrap":
                            RowCount = GrdDc.RowSel;
                            if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                            {
                                GrdDc[RowCount, 6] = FrmViewNew.listvar;
                                GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                                GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                                GrdDc[RowCount, 10] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                            }
                            else
                            {
                                MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                            }
                        break;
                    case "ScrapPart":
                            RowCount = GrdDc.RowSel;
                            if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                            {
                                GrdDc[RowCount, 6] = FrmViewNew.listvar;
                                GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                                GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                                GrdDc[RowCount, 10] = FrmViewNew.ListSubVar2;
                            }
                            else
                            {
                                MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                            }
                        break;
                    case "Trading":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "TradingPart":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "Tool":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "ToolPart":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "General":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "GeneralPart":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "Service":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = SW.SWGet_Name("UOM", "ViwMaterial", "Partno", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "ServicePart":
                        RowCount = GrdDc.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdDc, FrmViewNew.listvar, 5))
                        {
                            GrdDc[RowCount, 6] = FrmViewNew.listvar;
                            GrdDc[RowCount, 7] = FrmViewNew.ListSubVar;
                            GrdDc[RowCount, 9] = FrmViewNew.ListSubVar1;
                            GrdDc[RowCount, 10] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                        }
                        break;
                        
                        
                    case "Filter1":
                        TxtSDcNo.Text = FrmViewNew.listvar;
                        TxtSDcNo.ForeColor = Color.Black;
                        break;
                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtSCustCode.ForeColor = Color.Black;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }                           

        private void TxtDcNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDcNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDcNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_DcHd", "DCNo", TxtDcNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtDcNo.Text = "";
                            TxtDcNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CboPoType.Text != "Purchase Return")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Leave(object sender, EventArgs e)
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

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                }
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    if (CboPoType.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            FrmV.Show(this);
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

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                        e.Handled = true;
                    }                                                     
                    if (CboPoType.Text == "")
                    {
                        MessageBox.Show("Enter The Order Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CboPoType.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDcDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCustDcDt.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFirDt.Text = Convert.ToDateTime(Dtp3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtF3Dt.Text = Convert.ToDateTime(Dtp4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSchDt.Text = Convert.ToDateTime(Dtp5.Text).ToString("dd/MM/yyyy");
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
                if (GrdPack.CurrentCell.ColumnIndex == 0 || GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2)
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
                if (Convert.ToString(GrdPack.CurrentRow.Cells[0].Value) != "")
                {
                    GrdPack.CurrentRow.Cells[0].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[2].ReadOnly = false;
                }
                else
                {                   
                    GrdPack.CurrentRow.Cells[1].ReadOnly = true;
                    GrdPack.CurrentRow.Cells[2].ReadOnly = true;
                }
                if (GrdDc.ColSel == 7 || GrdDc.ColSel == 8)
                {
                    if (CboPoType.Text == "Manufacturing" || CboPoType.Text == "Labour Charges Only")
                    {
                        //ChkStockQty();
                    }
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
                if (GrdPack.CurrentCell.ColumnIndex == 0 || GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2)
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int selectedRow = GrdDc.Row;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdDc.ColSel == 2 && ChkEndBit.Checked == false)
                    {
                        Callsearch("CustPo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    else if (GrdDc.ColSel == 6 && Convert.ToString(GrdDc[selectedRow, 2]) == "" && GrdDc[selectedRow, 2] == null && ChkEndBit.Checked == true)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    else if (CboPoType.Text == "Purchase Return")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("PurchaseRet");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else if (CboPoType.Text == "RMSales")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("RMStock");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else if (CboPoType.Text == "Scrap")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Scrap");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                        //if (e.KeyCode == Keys.F1)
                        //{
                        //    if (GrdDc.ColSel == 10)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                    else if (CboPoType.Text == "Trading")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Trading");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                        //if (e.KeyCode == Keys.F1)
                        //{
                        //    if (GrdDc.ColSel == 10)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                    else if (CboPoType.Text == "Tool")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Tool");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                        //if (e.KeyCode == Keys.F1)
                        //{
                        //    if (GrdDc.ColSel == 10)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                    else if (CboPoType.Text == "Service")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Service");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                        //if (e.KeyCode == Keys.F1)
                        //{
                        //    if (GrdDc.ColSel == 10)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                    else if (CboPoType.Text == "General")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("General");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        }
                        //if (e.KeyCode == Keys.F1)
                        //{
                        //    if (GrdDc.ColSel == 10)
                        //    {
                        //        Callsearch("UOM");
                        //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //        FrmV.Show(this);
                        //    }
                        //}
                    }
                }







                if (e.KeyCode == Keys.F2)
                {
                    String PartCode, PoNo, PlanNo,PoLineNo;
                    PlanNo = Convert.ToString(GrdDc[selectedRow, 2]);
                    PoNo = Convert.ToString(GrdDc[selectedRow, 4]);
                    PartCode = Convert.ToString(GrdDc[selectedRow, 6]);
                    PoLineNo = Convert.ToString(GrdDc[selectedRow, 14]);
                    InnerDataDeleteF2(DtData2, PartCode, PoNo, PlanNo);
                    InnerDataDelF2(DtData1, PartCode, PoNo, PlanNo);
                    InnerDataMGrnDelF2(DtData3, PartCode, PoNo, PlanNo);

                    if (GrdDc.Rows.Count > 1)
                    {
                        SW.C1RowDelete(GrdDc);
                        SW.SWRowHeaderNocomp(GrdDc);
                    }
                }

                    if (GrdDc.ColSel == 13)
                    {
                        if (e.KeyCode == Keys.Delete)
                        {
                            int Row = GrdDc.RowSel;
                            int Col = GrdDc.ColSel;
                            GrdDc.Clear(ClearFlags.Content, Row, Col);
                        }
                    }

                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(GrdDc);
                        SW.SWRowHeaderNocomp(GrdDc);
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(GrdDc, GrdDc.Cols.Count, 13);
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtDcDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDcDt);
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
     
        private void TxtSchDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtSchDt);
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

        private void TxtCustDcDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCustDcDt);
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

        private void TxtF3Dt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtF3Dt);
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

        private void TotalPackQty()
        {
            int SelectedRow = GrdDc.Row;
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdPack.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value);
                _Rate = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdPack.Rows[i].Cells[2].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal.Text = _TotAmt.ToString();
                GrdDc[SelectedRow,9] = Convert.ToDouble(_TotAmt);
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
                ChkInnerStockQty();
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
                ChkInnerStockQty();                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                if (GrdDc.ColSel== 2 && ChkEndBit.Checked == false)
                {
                    lblhelp1.Visible = true;
                }
                else if (GrdDc.ColSel == 6 && Convert.ToString(GrdDc[SelectedRow, 2]) == "" && GrdDc[SelectedRow, 2] == null && ChkEndBit.Checked == true)
                {
                    lblhelp1.Visible = true;
                }               
                if (GrdDc.Rows.Count > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }                               
                if (Convert.ToString(GrdDc[SelectedRow,6]) == "")
                {
                    GrdDc[SelectedRow, 9] = textBox1.Text;
                    textBox1.ReadOnly = true;
                    GrdDc[SelectedRow, 11] = textBox2.Text;
                    textBox2.ReadOnly = true;
                    GrdDc[SelectedRow, 13] = textBox3.Text;
                    textBox3.ReadOnly = true;
                }
                else
                {
                    GrdDc[SelectedRow, 9] = textBox1.Text;
                    textBox1.ReadOnly = false;
                    GrdDc[SelectedRow, 11] = textBox2.Text;
                    textBox2.ReadOnly = false;
                    GrdDc[SelectedRow, 13] = textBox3.Text;
                    textBox3.ReadOnly = false;
                }               
                if (ChkQtyFlag == true)
                {
                    if (CboPoType.Text != "Purchase Return" && CboPoType.Text != "RMSales" && CboPoType.Text != "Scrap")
                    {
                        for (int i = 0; i < GrdDc.Rows.Count; i++)
                        {
                            Double PlanQty = 0.00;
                            PlanQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "ViwPlanDCPnd", "PlanNo", Convert.ToString(GrdDc[SelectedRow,2]), "OrderNo", Convert.ToString(GrdDc[SelectedRow,4]), "PartNo", Convert.ToString(GrdDc[SelectedRow,2])));                            
                            Double OldQty = 0.00;
                            OldQty = Convert.ToDouble(SW.SWGet_SumQtyfour("Qty", "Tbl_DcDt", "DCNo", TxtDcNo.Text + "/" + TxtAccYear.Text, "PlanNo", Convert.ToString(GrdDc[SelectedRow, 2]), "PONo", Convert.ToString(GrdDc[SelectedRow, 4]), "PartCode", Convert.ToString(GrdDc[SelectedRow, 6])));
                            PlanQty = PlanQty + OldQty;                            
                            Double Qty = Convert.ToDouble(GrdDc[SelectedRow,9]);
                            if (PlanQty < Qty)
                            {
                                MessageBox.Show("DC Quantity can not be greater then Plan Quantity:" + PlanQty, SW.strCompanyName);
                                GrdDc[SelectedRow,9] = "0.00";
                            }
                        }
                        if (CboPoType.Text == "Manufacturing" || CboPoType.Text == "Labour Charges Only")
                        {
                            //ChkStockQty();
                        }
                    }
                }
                if (CboPoType.Text == "RMSales")
                {
                    ChkRMStockQty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                lblhelp1.Visible = false;
                if (GrdDc.Rows.Count > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkStockQty()
        {
            check();
            int SelectedRow = GrdDc.Row;
            String PartType, PartNo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {
                SqlConnection con;
                con = SW.SwotConnection();
                PartType = Convert.ToString(GrdDc[i+1,1]);
                PartNo = Convert.ToString(GrdDc[i + 1, 6]);
                IssQty = Convert.ToDouble(GrdDc[i + 1, 9]);

                if (ChkEndBit.Checked == false)
                {
                    StrSql = "Select Sum(Quantity) Qty from Tbl_FinalStock where  ItemCode='" + PartNo + "' and round(Quantity,0)>=1 ";
                }
                else
                {
                    if (CmbEndBitType.Text == "Material")
                    {
                        StrSql = "Select Sum(Qty) Qty from ViwDcEndBit where  MaterialCode='" + PartNo + "' and round(Qty,0)>=1 ";
                    }
                    else if(CmbEndBitType.Text=="Part")
                    {
                        StrSql = "Select Sum(Qty) Qty from ViwDcEndBitPart where  PartNo='" + PartNo + "' and round(Qty,0)>=1 ";
                    }
                }
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Table");
                if (DS.Tables[0].Rows.Count>0)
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
                StrSql = "select Qty from Tbl_DcDt where DCNo='" + TxtDcNo.Text + "/" + TxtAccYear.Text + "'  and PartCode ='" + PartNo + "' ";
                DS = new DataSet();
                SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Tbl_DcDt");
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
                if (IssQty > SW.STRndFormatNo((StkQty + OldQty),2))
                {
                    MessageBox.Show("Available Stock Qty is ::" + StkQty);
                    GrdDc[SelectedRow,9] = "0.0";
                }
            }
        }

        private void ChkRMStockQty()
        {
            int SelectedRow = GrdDc.Row;
            String PartType, PartNo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {
                SqlConnection con;
                con = SW.SwotConnection();
                PartType = Convert.ToString(GrdDc[i+1,1]);
                PartNo = Convert.ToString(GrdDc[i+1,6]);
                IssQty = Convert.ToDouble(GrdDc[i+1,9]);
                StrSql = "Select Sum(Quantity) Qty from Tbl_GrnMatStock where  MaterialCode='" + PartNo + "' and round(Quantity,0)>=1 ";
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Tbl_GrnMatStock");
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
               
                StrSql = "select Qty from Tbl_DcDt where DCNo='" + TxtDcNo.Text + "/" + TxtAccYear.Text + "'  and PartCode ='" + PartNo + "' ";
                DS = new DataSet();
                SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Tbl_GrnMatStock");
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
                if (IssQty > SW.STRndFormatNo((StkQty + OldQty), 2))
                {
                    MessageBox.Show("Available Stock Qty is ::" + StkQty);
                    GrdDc[SelectedRow,9]= "0.0";
                }
            }
        }

        private void TxtCustDcDt_Enter(object sender, EventArgs e)
        {
            try
            {                
                SW.VisibleF1Hlp(Dtp2, LblDate, 0);
                LblDate.Visible = true;               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustDcDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtF3Dt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Dtp4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtF3Dt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtF3Dt.Text != "")
                {
                    if (TxtF3Dt.Text.Length < 10)
                    {
                        SW.IsDate(TxtF3Dt.Text);
                        TxtF3Dt.Clear();                        
                    }
                    else if (TxtF3Dt.Text != "")
                    {
                        if (SW.EntryDtChk("57 F3 Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtF3Dt.Text), "Delevery Challan Date") == false)
                        {
                            TxtF3Dt.Text = "";                           
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Dtp5, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSchDt.Text != "")
                {
                    if (TxtSchDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtSchDt.Text);
                        TxtSchDt.Clear();                       
                    }
                    else if (TxtSchDt.Text != "")
                    {
                        if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtSchDt.Text), "Delevery Challan Date") == false)
                        {
                            TxtSchDt.Text = "";                           
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFirDt_Enter(object sender, EventArgs e)
        {
            try
            {               
                SW.VisibleF1Hlp(Dtp3, LblDate, 0);
                LblDate.Visible = true;               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFirDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDC_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdBatch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBatch.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Jobcard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label12, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDcDt.Text != "")
                {
                    if (TxtDcDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtDcDt.Text);
                        TxtDcDt.Clear();                       
                    }
                }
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

        private void CboPoType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboPoType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdDc_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int SelectedRow = GrdDc.Row;
                if (GrdDc.ColSel== 2 && ChkEndBit.Checked == false)
                {
                    Callsearch("CustPo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.Show(this);
                }
                else if (GrdDc.ColSel == 6 && Convert.ToString(GrdDc[SelectedRow, 2]) == "" && GrdDc[SelectedRow, 2] == null && ChkEndBit.Checked == true)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.Show(this);
                }
                else if (CboPoType.Text == "Purchase Return")
                {
                    if (GrdDc.ColSel== 6)
                    {
                        Callsearch("PurchaseRet");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                }
                else if (CboPoType.Text == "RMSales")
                {
                    if (GrdDc.ColSel== 6)
                    {
                        Callsearch("RMStock");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                }
                else if (CboPoType.Text == "Scrap")
                {
                    if (GrdDc.ColSel == 6)
                    {
                        Callsearch("Scrap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    if (GrdDc.ColSel== 10)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobDcNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobDcNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtJobPartNo_KeyDown(object sender, KeyEventArgs e)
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

        private void txtJobPartNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobDcDate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobDcDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobPartName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobQty_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobQty_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobTotal_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobTotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPDcNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPDcNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPDcdate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPDcdate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSchTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtSchTime);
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

        private void TxtReqTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtReqTime);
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

        private void TxtDeliTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtDeliTime);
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

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string PONo, PartNo, PlanNo;
            Double qty = 0, JobQty = 0;
            bool StrFlag = true;
            try
            {
                if (CboPoType.Text != "Purchase Return" && CboPoType.Text!="RMSales" && CboPoType.Text !="Scrap")
                {
                    for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
                    {
                        PlanNo = Convert.ToString(GrdDc[i+1,2]);
                        PONo = Convert.ToString(GrdDc[i + 1, 4]);
                        PartNo = Convert.ToString(GrdDc[i + 1, 6]);
                        qty = Convert.ToDouble(GrdDc[i + 1, 9]);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["DCNo"].ToString() == TxtDcNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["PlanNo"].ToString() == PlanNo) & (DtData2.Rows[inti]["PONo"].ToString() == PONo) & (DtData2.Rows[inti]["PartCode"].ToString() == PartNo))
                            {
                                JobQty = JobQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (qty != JobQty)
                        {
                            MessageBox.Show("Packed Quantity and JobCard Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        JobQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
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

        private void QuantityCal()
        {
            Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdPack.RowCount - 1; i++)
            {
                int SelectedRow = GrdDc.Row;
                _Qty = Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value);
                _Rate = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdPack.Rows[i].Cells[2].Value = Convert.ToDouble(_Amount);              
                _GridAmount = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal.Text = _TotAmt.ToString();
                GrdDc[SelectedRow,9] = Convert.ToDouble(_TotAmt);
            }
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

        private void GrdDc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
           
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

        private void ChkInnerStockQty()
        {
            check();
            int SelectedRow = GrdDc.Row;
            String PartNo;
            Double IssQty, StkQty, OldQty;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GrdBatch.RowCount - 1; i++)
            {
                SqlConnection con;
                con = SW.SwotConnection();
                PartNo = Convert.ToString(GrdDc[SelectedRow,6]);
                IssQty = Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value);
                if (ChkEndBit.Checked == false)
                {
                    StrSql = "Select Sum(Quantity) Qty from Tbl_FinalStock where  ItemCode='" + PartNo + "' and JobCardNo='" + Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) + "'  and firno='" + Convert.ToString(GrdBatch.Rows[i].Cells[2].Value) + "'  and round(Quantity,0)>=1 ";
                }
                else
                {
                    if (CmbEndBitType.Text == "Material")
                    {
                        StrSql = "Select Sum(Qty) Qty from ViwDcEndBitJob where  MaterialCode='" + PartNo + "' and JobCardNo='" + Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) + "' and round(Qty,0)>=1 ";
                    }
                    else
                    {
                        StrSql = "Select Sum(Qty) Qty from ViwDcEndBitJobPart where  PartNo='" + PartNo + "' and JobCardNo='" + Convert.ToString(GrdBatch.Rows[i].Cells[0].Value) + "' and round(Qty,0)>=1 ";
                    }
                }
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Table");
                if (DS.Tables[0].Rows.Count>0)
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
                string Com=TxtDcNo.Text + "/" + TxtAccYear.Text;               
                StrSql = "select Qty from Tbl_DcJobCard where DcNo='" + Com + "' and PartCode ='" + PartNo + "'";
                DS = new DataSet();
                SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Tbl_DcJobCard");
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
                    MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty,SW.strCompanyName);
                    GrdBatch.Rows[i].Cells[1].Value = "0.0";
                }
            }            
        }

        private void FrmDC_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Delivery Challan");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustDcDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Customer DC Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtCustDcDt.Text), "Delevery Challan Date") == false)
                    {
                        TxtCustDcDt.Text = "";
                        TxtCustDcDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFirDt.Text != "")
                {
                    if (SW.EntryDtChk("FIR Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtFirDt.Text), "Delevery Challan Date") == false)
                    {
                        TxtFirDt.Text = "";
                        TxtFirDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtF3Dt.Text != "")
                {
                    if (SW.EntryDtChk("57 F3 Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtF3Dt.Text), "Delevery Challan Date") == false)
                    {
                        TxtF3Dt.Text = "";
                        TxtF3Dt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSchDt.Text != "")
                {
                    if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtDcDt.Text), Convert.ToDateTime(TxtSchDt.Text), "Delevery Challan Date") == false)
                    {
                        TxtSchDt.Text = "";
                        TxtSchDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkEndBit_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                GrdDc.Rows.Count=1;
                if (ChkEndBit.Checked == true)
                {
                    CmbEndBitType.Enabled = true;
                }
                else
                {
                    CmbEndBitType.SelectedIndex = -1;
                    CmbEndBitType.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbEndBitType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbEndBitType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }             

        private void CboPoType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit .Text =="&Submit")
                {
                    CodeGen();
                    GrdDc.Rows.Count=1;
                    GrdDc.Rows.Count = 2;
                }
                if (CboPoType.Text == "Purchase Return")
                {
                    LblCustCode.Text = "Supplier Code   :";
                    LblCustName.Text = "Supplier Name   :";
                    GrdDc.Rows.Count = 1;
                    GrdDc.Rows.Count = 2;            
                }
                if(StrAction == "Update")
                {
                    LblCustCode.Text = "Customer Code :";
                    LblCustName.Text = "Customer Name :";
                }
                else
                {
                    LblCustCode.Text = "Customer Code :";
                    LblCustName.Text = "Customer Name :";
                    TxtCustcode.Clear();
                    TxtCustName.Clear();                    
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
                    if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(TxtLocationCode.Text + TxtDcNo.Text + '/' + TxtAccYear.Text), "", "", "Invoice"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GrdDc))
                    {
                        if (CboPoType.Text == "Scrap" || CboPoType.Text == "General" || CboPoType.Text == "Trading" || CboPoType.Text == "Tool" || CboPoType.Text == "Service")
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                if (BtnSubmit.Text == "&Update")
                                {
                                    CboPoType.Enabled = false;
                                }
                                else
                                {
                                    CboPoType.Enabled = true;
                                }
                            }
                        }
                        //else if (CboPoType.Text == "Genral")
                        //{
                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //        if (BtnSubmit.Text == "&Update")
                        //        {
                        //            CboPoType.Enabled = false;
                        //        }
                        //        else
                        //        {
                        //            CboPoType.Enabled = true;
                        //        }
                        //    }
                        //}
                        //else if (CboPoType.Text == "Trading")
                        //{
                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //        if (BtnSubmit.Text == "&Update")
                        //        {
                        //            CboPoType.Enabled = false;
                        //        }
                        //        else
                        //        {
                        //            CboPoType.Enabled = true;
                        //        }
                        //    }
                        //}
                        //else if (CboPoType.Text == "Tool")
                        //{
                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //        if (BtnSubmit.Text == "&Update")
                        //        {
                        //            CboPoType.Enabled = false;
                        //        }
                        //        else
                        //        {
                        //            CboPoType.Enabled = true;
                        //        }
                        //    }
                        //}
                        //else if (CboPoType.Text == "Service")
                        //{
                        //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //    {
                        //        ChangeRecord(StrAction);
                        //        if (BtnSubmit.Text == "&Update")
                        //        {
                        //            CboPoType.Enabled = false;
                        //        }
                        //        else
                        //        {
                        //            CboPoType.Enabled = true;
                        //        }
                        //    }
                        //}
                        else
                        {
                            if (SW.SWGridValidate(GrdBatch))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    if (BtnSubmit.Text == "&Update")
                                    {
                                        CboPoType.Enabled = false;
                                    }
                                    else
                                    {
                                        CboPoType.Enabled = true;
                                    }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);               
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdPack.Rows.Clear();
                    GrdBatch.Rows.Clear();
                    GrdDc.Rows.Count=1;

                    GrdMGrnno.Rows.Fixed = 1;
                    DtData3.Rows.Clear();

                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";                   
                    CodeGen();
                    GrdDc.Rows.Count = 2;
                    TxtCustcode.Focus();
                    if (BtnSubmit.Text == "&Update")
                    {
                        CboPoType.Enabled = false;
                    }
                    else
                    {
                        CboPoType.Enabled = true;
                    }
                    ChkNew1.Visible = false;
                    //lblreason.Visible = false;
                    //TxtReason.Visible = false;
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
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                dateTimePicker2.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                WaterMark();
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
                int selectedRow = GrdType.Row;
                if (Convert.ToString(GrdType[selectedRow,1]) != "")
                {
                    if (GrdType.ColSel == 5)
                    {
                        SW.SetFunctionalrights("Marketing", "Delivery Challan");
                        FrmDC_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtDcNo.Text = sps[0];
                        TxtAccYear.Text = sps[1];
                        GrdMGrnno.Rows.Fixed = 1;
                        DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                        DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectPack");
                        DisplayJobCard(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                        DisplayMGrnno(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                        TbCtrlDc.SelectedTab = Add;
                        CboPoType.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Marketing", "Delivery Challan");
                        StrAction = "Delete";
                        FrmDC_Activated("", e);
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        string DCNo = Convert.ToString(GrdType[selectedRow, 1]);
                        string TblDCNo = SW.SWGet_Name("DCNo", "Tbl_DcHd", "DCNo", DCNo);
                        if (DCNo == TblDCNo)
                        {
                            if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "Invoice"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    DataTable DeleteDtData = new DataTable();
                                    string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    TxtDcNo.Text = sps[0];
                                    TxtAccYear.Text = sps[1];
                                    GrdMGrnno.Rows.Fixed = 1;
                                    DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                                    DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                                    DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectPack");
                                    DisplayJobCard(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                    DisplayMGrnno(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                    ChangeRecord(StrAction);
                                    TxtSDcNo.Clear();
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            FillGrid("FillGrid1");
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            CmbPageSize.SelectedIndex = 1;
                            CmbPageSize.SelectedIndex = 0;
                            FillGrid("FillGrid1");
                            if (GrdType.Rows.Count > 1)
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                            }
                            else
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = true;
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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
        }

        private void TxtSDcNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDcNo_Enter(object sender, EventArgs e)
        {
            if (TxtSDcNo.Text == "Press F1 For Choose")
            {
                TxtSDcNo.Text = "";
                TxtSDcNo.ForeColor = Color.Black;
            }     
        }

        private void TxtSDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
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

        private void TxtSDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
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

        private void TxtSDcNo_Leave(object sender, EventArgs e)
        {
            if (TxtSDcNo.Text.Length == 0)
            {
                TxtSDcNo.Text = "Press F1 For Choose";
                TxtSDcNo.ForeColor = Color.LightGray;
            }          
        }

        private void FrmDC_Activated(object sender, EventArgs e)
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

        private void TxtSDcNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void GrdDc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int CurrentRow = GrdDc.Row;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdDc.ColSel == 2 && ChkEndBit.Checked == false)
                    {
                        Callsearch("CustPo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    else if (GrdDc.ColSel == 6 && Convert.ToString(GrdDc[CurrentRow,2]) == "" && GrdDc[CurrentRow,2] == null && ChkEndBit.Checked == true)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        FrmV.Show(this);
                    }
                    else if (CboPoType.Text == "Purchase Return")
                    {

                        if (GrdDc.ColSel == 6)
                        {
                            Callsearch("PurchaseRet");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            FrmV.Show(this);
                        }
                    }
                    else if (CboPoType.Text == "RMSales")
                    {
                        if (GrdDc.ColSel == 6)
                        {
                            Callsearch("RMStock");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            FrmV.Show(this);
                        }
                    }
                    else if (CboPoType.Text == "Scrap")
                    {
                        if (GrdDc.ColSel == 6)
                        {
                            Callsearch("Scrap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            FrmV.Show(this);
                        }
                        //if (GrdDc.ColSel == 10)
                        //{
                        //    Callsearch("UOM");
                        //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                        //    FrmV.Show(this);
                        //}
                    }
                    else if (CboPoType.Text == "Trading")
                    {
                        
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Trading");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                    else if (CboPoType.Text == "Tool")
                    {
                        
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Tool");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                    else if (CboPoType.Text == "Service")
                    {
                        
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Service");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                    else if (CboPoType.Text == "General")
                    {
                           if (GrdDc.ColSel == 6)
                            {
                                Callsearch("General");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    CboPoType.Enabled = false;
                }
                else
                {
                    CboPoType.Enabled = true;
                }
                if (TbCtrlDc.SelectedTab.Text == "Edit")
                {
                    if (GrdType.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdPack.Rows.Clear();
                        GrdBatch.Rows.Clear();                       
                        GrdDc.Rows.Count = 1;

                        GrdMGrnno.Rows.Fixed = 1;
                        DtData3.Rows.Clear();
                          

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker1);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustcode.Enabled = true;
                        }
                        else
                        {
                            TxtCustcode.Enabled = false;
                        }

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdDc.Rows.Count = 2;
                        int currenrow = GrdDc.Row;
                       
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustcode.Enabled = true;
                        }
                        else
                        {
                            TxtCustcode.Enabled = false;
                        }

                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                     
                    }
                }

                else
                {
                    
                    TxtDcDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();

                        GrdMGrnno.Rows.Fixed = 1;
                        DtData3.Rows.Clear();

                        GrdDc.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdDc.Rows.Count = 2;
                        TxtDcDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustcode.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustcode.Enabled = true;
                        }
                        else
                        {
                            TxtCustcode.Enabled = false;
                        }

                    }
                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdBatch.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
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

        private void GrdDc_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
           
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdDc_Click(object sender, EventArgs e)
        {
            try
            {
                int CurrentRow = GrdDc.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(GrdDc[CurrentRow,7])))
                {

                    if (GrdDc.ColSel == 8)
                    {
                        TxtPartNo.Text = Convert.ToString(GrdDc[CurrentRow, 6]);
                        TxtPartName.Text = Convert.ToString(GrdDc[CurrentRow, 7]);
                        TxtPDcNo.Text = TxtDcNo.Text + "/" + TxtAccYear.Text;
                        TxtPDcdate.Text = TxtDcDt.Text;
                        TxtPoLineNo.Text = Convert.ToString(GrdDc[CurrentRow, 14]);
                        Packing.Visible = true; 
                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;
                        GrpJobCard.Visible = false;                                                                      
                        //GrdDc.Visible = false;
                        Packing.Width = 750;
                        Packing.Height = 320;
                        Packing.Left = (this.Width / 2) - (Packing.Width / 2);
                        Packing.Top = (this.Height / 2) - (Packing.Height / 2);
                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");
                        }
                        TotalPackQty();
                        //MainVisibleStatus("Disable", this);
                    }
                    else if (GrdDc.ColSel == 12 & Convert.ToDouble(GrdDc[CurrentRow, 9]) > 0)
                    {
                        TxtJobPartNo.Text = Convert.ToString(GrdDc[CurrentRow, 6]);
                        TxtJobPartName.Text = Convert.ToString(GrdDc[CurrentRow, 7]);
                        TxtJobDcNo.Text = TxtDcNo.Text + "/" + TxtAccYear.Text;
                        TxtJobQty.Text = Convert.ToString(GrdDc[CurrentRow, 9]);
                        Txtpoline.Text = Convert.ToString(GrdDc[CurrentRow, 14]);
                        TxtJobDcDate.Text = TxtDcDt.Text;
                        GrpJobCard.Visible = true;
                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;                        
                        Packing.Visible = false;
                        //GrdDc.Visible = false;
                        GrpJobCard.Width = 750;
                        GrpJobCard.Height = 320;
                        GrpJobCard.Left = (this.Width / 2) - (GrpJobCard.Width / 2);
                        GrpJobCard.Top = (this.Height / 2) - (GrpJobCard.Height / 2);
                        if (DtData2.Rows.Count >= 1)
                        {
                            FillInnerGrid1(DtData2, "DtData2");
                        }
                        TotalJobQty();
                        //MainVisibleStatus("Disable", this);
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdDc_DoubleClick(object sender, EventArgs e)
        {
           try
            {
                if (CboPoType.Text == "Scrap")
                    {
                        
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Scrap");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                   if (CboPoType.Text == "Trading")
                    {
                        
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Trading");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                     if (CboPoType.Text == "Tool")
                    {
                           if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Tool");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                     if (CboPoType.Text == "Service")
                    {
                          if (GrdDc.ColSel == 6)
                            {
                                Callsearch("Service");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                       
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
                     if (CboPoType.Text == "General")
                    {
                       
                            if (GrdDc.ColSel == 6)
                            {
                                Callsearch("General");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                                FrmV.Show(this);
                            }
                        
                        
                            //if (GrdDc.ColSel == 10)
                            //{
                            //    Callsearch("UOM");
                            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                            //    FrmV.Show(this);
                            //}
                        
                    }
               
                int SelectedRow = GrdDc.Row;
                if (GrdDc.ColSel== 2 && ChkEndBit.Checked == false)
                {
                    Callsearch("CustPo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.Show(this);
                }
       }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void Emp()
        {
            if (TxtSDcNo.Text == "Press F1 For Choose")
            {
                TxtSDcNo.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
        }
        private void FillGrid(string Event)
        {
            //GrdType.Rows.Count = 1;

            if (Event == "FillGrid")
            {
                dt = BL.Dcselect("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            }

            if (Event == "Get")
            {
                dt = BL.Dcselect(TxtSDcNo.Text, "Get", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "");

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.Dcselect(TxtSDcNo.Text, "FillGrid1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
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

                    //for (int i = 0; i < row; i++)
                    //{
                    //    GrdType.Rows.Add();
                    //    if (Event == "FillGrid1")
                    //    {
                    //        GrdType[i + 1, 0] = dt.Tables[0].Rows[i]["RowNumber"].ToString();
                    //    }
                    //    GrdType[i + 1, 1] = dt.Tables[0].Rows[i]["DCNo"].ToString();
                    //    GrdType[i + 1, 2] = Convert.ToDateTime(dt.Tables[0].Rows[i]["DCDt"]).ToString("dd/MM/yyyy");
                    //    GrdType[i + 1, 3] = dt.Tables[0].Rows[i]["CustCode"].ToString();
                    //    GrdType[i + 1, 4] = dt.Tables[0].Rows[i]["CustomerName"].ToString();
                    //}
                

                //if (Event != "FillGrid1")
                //{
                //    SW.SWRowHeaderNocomp(GrdType);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void WaterMark()
        {
            TxtSCustCode.ForeColor = Color.LightGray;
            TxtSCustCode.Text = "Press F1 For Choose";
            this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
            this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);

            TxtSDcNo.ForeColor = Color.LightGray;
            TxtSDcNo.Text = "Press F1 For Choose";
            this.TxtSDcNo.Leave += new System.EventHandler(this.TxtSDcNo_Leave);
            this.TxtSDcNo.Enter += new System.EventHandler(this.TxtSDcNo_Enter);
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
            FrmV.ShowDialog(this);   
        }

        private void TxtSCustCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
                TxtSCustCode.ForeColor = Color.Black;
            }
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.Handled = true;
            } 
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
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

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid");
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

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.Dcselect("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy"); 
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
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
                               // FrmDC_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtLocationCode.Text = sps[0];
                                TxtDcNo.Text = sps[1];
                                TxtAccYear.Text = sps[2];
                                GrdMGrnno.Rows.Fixed = 1;
                                DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectPack");
                                DisplayJobCard(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                DisplayMGrnno(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                TbCtrlDc.SelectedTab = Add;
                                CboPoType.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "Invoice"))
                                {
                               

                                }
                                else
                                {
                                    BtnSubmit.Enabled = false;
                                }
                                ChkNew1.Visible = true;
                                //TxtReason.ReadOnly = true;
                                //txtCancelDt.ReadOnly = true;
                                //lblreason.Visible = true;
                                //TxtReason.Visible = true;
                            }
                            else if (GrdType.ColSel == 6)
                            {
                                StrAction = "Delete";
                               // FrmDC_Activated("", e);
                                string DCNo = Convert.ToString(GrdType[selectedRow, 1]);
                                string TblDCNo = SW.SWGet_Name("DCNo", "Tbl_DcHd", "DCNo", DCNo);
                                if (DCNo == TblDCNo)
                                {
                                    if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "Invoice"))
                                    {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            DataTable DeleteDtData = new DataTable();
                                            string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                                            string[] sps;
                                            sps = sp.Split("/".ToCharArray());
                                            TxtDcNo.Text = sps[1];
                                            TxtAccYear.Text = sps[2];
                                            GrdMGrnno.Rows.Fixed = 1;
                                            StrAction = "Delete";
                                            BtnSubmit.Text = "&Delete";
                                            DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                                            DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                                            DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectPack");
                                            DisplayJobCard(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                            DisplayMGrnno(Convert.ToString(GrdType[selectedRow, 1]), "SelectJobCard");
                                            ChangeRecord(StrAction);
                                            TxtSDcNo.Clear();
                                            FillGrid("FillGrid1");
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            this.CurrentPageIndex = 1;
                                            TxtPageNo.Text = CurrentPageIndex.ToString();
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            CmbPageSize.SelectedIndex = 1;
                                            CmbPageSize.SelectedIndex = 0;
                                            FillGrid("FillGrid1");
                                            if (GrdType.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid("FillGrid1");
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    this.CurrentPageIndex = 1;
                                    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    CmbPageSize.SelectedIndex = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    FillGrid("FillGrid1");
                                    if (GrdType.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                    }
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

        private void button2_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            Emp1();
        }
        private void Emp1()
        {
            if (TxtSCustCode.Text == "")
            {
                TxtSCustCode.ForeColor = Color.Gray;
                TxtSCustCode.Text = "Press F1 For Choose";
                this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
                this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
            }
            if (TxtSDcNo.Text == "")
            {
                TxtSDcNo.ForeColor = Color.Gray;
                TxtSDcNo.Text = "Press F1 For Choose";
                this.TxtSDcNo.Leave += new System.EventHandler(this.TxtSDcNo_Leave);
                this.TxtSDcNo.Enter += new System.EventHandler(this.TxtSDcNo_Enter);

            }

        }

        private void GrdDc_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GrdDc.Cols[9].Editor = this.textBox1;
            GrdDc.Cols[11].Editor = this.textBox2;
            GrdDc.Cols[13].Editor = this.textBox3;
        }
        private void check()
        {
            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdDc[i + 1, 9]) == "")
                {
                    GrdDc[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdDc[i + 1, 11]) == "")
                {
                    GrdDc[i + 1, 11] = "0.00";
                }

            }
        }

        private void GrdDc_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = true;
                LblInsRow.Visible = true;
                lblrow.Visible = true;
            }
        }
        private void GrdDc_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = false;
                LblInsRow.Visible = false;
                lblrow.Visible = false;
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallan");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
        }

        private void GrdType_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdType);
            GrdType.Select(1, 1);
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox5.Visible = false;
        }

        private void TxtMGrnno_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox5.Visible = true;
        }

        private void TxtMItemCode_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox5.Visible = true;
        }

        private void GrdDc_DockChanged(object sender, EventArgs e)
        {

        }

        private void ChkNew1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkNew1.Checked == true)
            {
                lblreason.Visible = true;
                TxtReason.Visible = true;
                txtCancelDt.Visible = true;
                DTPC.Visible = true;
            }
            else
            { 
                lblreason.Visible = false;
                TxtReason.Visible = false;
                txtCancelDt.Visible = false;
                DTPC.Visible = false;
            }
        }

        private void TxtDcDt_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTPCl_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    txtCancelDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTPC_ValueChanged(object sender, EventArgs e)
        {
            string Date1 = SW.SWDateNow().ToString("hh:mm:ss");
            txtCancelDt.Text = Convert.ToDateTime(DTPC.Text).ToString("dd/MM/yyyy") + " " + Date1;
        }

        private void TxtReason_TextChanged(object sender, EventArgs e)
        {
            if (ChkNew1.Enabled == false)
            {
                TxtReason.ReadOnly = true;
            }
            else
            {
                TxtReason.ReadOnly = false;
            }
        }

        private void txtCancelDt_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void txtCancelDt_TextChanged_1(object sender, EventArgs e)
        {
            if (ChkNew1.Enabled == false)
            {
                TxtReason.ReadOnly = true;
            }
            else
            {
                TxtReason.ReadOnly = false;
            }
        }

        private void TxtFirDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFirDt);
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

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {

        }

               
    }
}
