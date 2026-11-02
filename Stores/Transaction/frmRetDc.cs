using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Threading.Tasks;
using System.Threading;


namespace SWOT_MFG
{
    public partial class frmRetDc : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();
        String StrAction,ErrorResult;
        int IncNo;
        String a;
        String PopUp = "";
        String RetDc = "Returnable DC";
        DataTable DtData1, DtData2, DtData3, DtData4;
        DataRow DRow1 = null;
        DataRow DRow2 = null;
        DataRow DRow3 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();


        public frmRetDc(String RetDC="")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(RetDC))
            {
                TbReturn.TabPages.Remove(Edit);
                StrAction = "Update";
                BtnSubmit.Text = "&Update";
                string sp = Convert.ToString(RetDC);
                TxtDCNo.Text = Convert.ToString(RetDC);
                string[] no = sp.Split('/');
                TxtDCNo.Text = no[0].Substring(no[0].Length - 5, 5);
                TxtAccYear.Text = Convert.ToString(RetDC);
                DisplayHeaderTable(RetDC);
                DisplayDtTable(RetDC);
                PopUp = "11";
                TbReturn.SelectedTab = Add;
                if (BtnSubmit.Text == "&Submit")
                {
                    CmbDcType.Enabled = true;
                }
                else
                {
                    CmbDcType.Enabled = false;
                }
            }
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
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;
            BtnCancel.Enabled = false;
            

        }
        private void frmRetDc_Load(object sender, EventArgs e)
        {
            try
            {
                if (PopUp == "")
                {
                    SW.SetFunctionalrights("Stores", "Returnable DC");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    SW.SWGridColor(GrdRetDc);
                    SW.SWGridColor(GrdOperation);
                    DTP1.Value = DateTime.Now;
                    DTP2.Value = DateTime.Now;
                    SW.SWRowHeaderNo(GrdOperation);
                    GrdRetDc.Enabled = true;
                    SW.SWRowHeaderNo(GrdRetDc);
                    SW.SWFormButtonStatus(this, "");
                    //   FillGrid();
                    AutoComplete();
                    CodeGen();
                    DtData2 = new DataTable();
                    DtData2.Columns.Add(new DataColumn("DCNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("PartCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Qty", typeof(double)));
                    DtData2.Columns.Add(new DataColumn("CSMNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("Rowno", typeof(int)));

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

                    DtData4 = new DataTable();
                    DtData4.Columns.Add("CustDCNo", typeof(String));
                    DtData4.Columns.Add("CustDCDate", typeof(String));

                    //if (cmbStockType.Text == "Customer Rejection")
                    //{
                    //    GrdRetDc.Columns[9].Visible = true;

                    //}
                    //else
                    //{
                    //    GrdRetDc.Columns[9].Visible = false;

                    //}

                    txtPreparedBy.Text = MdlAuto.StrUserName;

                }
                
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectRetDc(MdlAuto.StrAccYear,"Fill","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)                
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DcNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {
          
            DataSet DS = new DataSet();
            DS = BL.SelectRetDc(MdlAuto.StrAccYear, "ShowFill","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
         }
       
        private void frmRetDc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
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
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }              
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
       
        private void CodeGen()
        {
            if(BtnSubmit.Text=="&Submit")
            {
            //IncNo = SW.SWGetMaxCode("Tbl_RetDcHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            IncNo = SW.SWGetMaxCode("Tbl_RetDcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
            TxtDCNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            TxtDCDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtDCDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtDCDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
         
            }
        }
        
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                IncNo = SW.SWGetMaxCode("Tbl_RetDcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                TxtDCNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
            int cmt = 0;
            int dtcount = 0;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String a = Convert.ToString(SW.STGenAccYear().ToString());
            String b = Convert.ToString(a.Substring(2, 3).ToString());
            String c = Convert.ToString(a.Substring(7, 2).ToString());


            string com = "RDC" + TxtDCNo.Text + "/" + Convert.ToString((b + c).ToString());

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DcNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcType", typeof(double)));
            DtData.Columns.Add(new DataColumn("ReturnType", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReuseItem", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobcardNo", typeof(string)));

            DtData.Columns.Add(new DataColumn("rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));

            DtData.Columns.Add(new DataColumn("tax", typeof(string)));

            DtData.Columns.Add(new DataColumn("cgstper", typeof(string)));
            DtData.Columns.Add(new DataColumn("cgstamt", typeof(string)));
            DtData.Columns.Add(new DataColumn("sgstper", typeof(string)));
            DtData.Columns.Add(new DataColumn("sgstamt", typeof(string)));
            DtData.Columns.Add(new DataColumn("igstper", typeof(string)));
            DtData.Columns.Add(new DataColumn("igstamt", typeof(string)));
            DtData.Columns.Add(new DataColumn("Netamt", typeof(string)));

            for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                //DRow["DcNo"] = TxtDCNo.Text + '/' + TxtAccYear.Text;
                DRow["DcNo"] = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                DRow["ItemName"] = Convert.ToString(GrdRetDc.Rows[i].Cells[2].Value);
                DRow["Purpose"] = Convert.ToString(GrdRetDc.Rows[i].Cells[3].Value);
                DRow["Qty"] = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                DRow["Uom"] = Convert.ToString(GrdRetDc.Rows[i].Cells[5].Value);
                DRow["DcType"] = Convert.ToDouble(GrdRetDc.Rows[i].Cells[6].Value);
                DRow["ReturnType"] = Convert.ToString(GrdRetDc.Rows[i].Cells[7].Value); 
                DRow["Remarks"] = Convert.ToString(GrdRetDc.Rows[i].Cells[8].Value);
                DRow["ReuseItem"] = Convert.ToString(GrdRetDc.Rows[i].Cells[9].Value);
                DRow["JobcardNo"] = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);


                DRow["rate"] = Convert.ToString(GrdRetDc.Rows[i].Cells[12].Value);

                DRow["Amount"] = Convert.ToString(GrdRetDc.Rows[i].Cells[13].Value);

                DRow["tax"] = Convert.ToString(GrdRetDc.Rows[i].Cells[14].Value);
                DRow["cgstper"] = Convert.ToString(GrdRetDc.Rows[i].Cells[15].Value);
                DRow["cgstamt"] = Convert.ToString(GrdRetDc.Rows[i].Cells[16].Value);
                DRow["sgstper"] = Convert.ToString(GrdRetDc.Rows[i].Cells[17].Value);
                DRow["sgstamt"] = Convert.ToString(GrdRetDc.Rows[i].Cells[18].Value);
                DRow["igstper"] = Convert.ToString(GrdRetDc.Rows[i].Cells[19].Value);
                DRow["igstamt"] = Convert.ToString(GrdRetDc.Rows[i].Cells[20].Value);
                DRow["Netamt"] = Convert.ToString(GrdRetDc.Rows[i].Cells[21].Value);

                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                cmt = Convert.ToInt32(DtAllocate.Compute("Sum (DcType)", string.Empty));
                dtcount = DtAllocate.Rows.Count;
            }
            DtAllocate2 = DtData2;
            DtAllocate3 = DtData3;

            ////if (cmt == 0 || cmt == dtcount)
            //{
            DtInsert = BL.RetDc(Convert.ToString(com),
                  TxtDCDate.Text, TxtAccYear.Text, TxtDCNo.Text, CmbDcType.Text, CmbDesMode.Text, TxtPartyCode.Text,
              TxtPartyName.Text, TxtReffNo.Text, TxtReffDate.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,
              (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
              FlagType, CmbType.Text, DtAllocate, TxtLocCode.Text, cmbStockType.Text, TxtRetGRNNo.Text, TxtRetGRNDate.Text, TxtVehicle.Text,
              CmbBillType.Text, DtAllocate2, DtAllocate3, TxtPoNo.Text, txtCustCode.Text, txtPreparedBy.Text, txtApprovedBy1.Text, TxtCustDcNo.Text, TxtCustDcDt.Text
                , textBox1.Text, textBox2.Text, textBox3.Text, textBox4.Text, textBox5.Text);
            //}
            //else
            //{
            //    MessageBox.Show("Returnable Should be either fully checked or full empty");
            //    return;
            //}

            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    //ShowRpt();
                    FrmRptView frmrep = new FrmRptView("Reports\\ReturnableDC.rpt", ("({Tbl_RetDcHd.DcNo} = '") + TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                DtData.Rows.Clear();
                GrdRetDc.Rows.Clear();
                SW.SWCntrlsClear(this);
                GrdMGrnno.DataSource = null;
                GrdMGrnno.Rows.Count = 1;
                GrdMGrnno.Rows.Count = 2;
                cmbStockType.SelectedIndex = -1;
                SW.SetFunctionalrights("Stores", "Returnable DC");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                GrdRetDc.Columns[10].Visible = false;
                if (BtnSubmit.Text == "&Submit")
                {
                    CmbDcType.Enabled = true;
                }
                else
                {
                    CmbDcType.Enabled = false;
                }
                
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                CodeGen();
                AutoComplete();
                TxtPoNo.Visible = false;
                label6.Visible = false;
                txtPreparedBy.Text = MdlAuto.StrUserName;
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
                    case "RetDc":
                        if (txt1Code.Text != "")
                        {
                            SW.SWComSearch("select distinct a.DcNo,a.SupplierCode,a.SupplierName,b.ItemName  from Tbl_RetDcHd a, Tbl_RetdcDt b where a.DcNo=b.DcNo and b.ItemCode='" + txt1Code.Text + "'", "RetDc", "a.DcNo", "a.SupplierCode", this, "Where", "Dc No", "Party Code", "desc", "a.SupplierName", "Party Name", "b.ItemName", "ItemName", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                        SW.SWComSearch("select DcNo,SupplierCode,SupplierName from Tbl_RetDcHd where AccYear='" + MdlAuto.StrAccYear + "'", "RetDc", "DcNo", "SupplierCode", this, "Where", "Dc No", "Party Code", "desc", "SupplierName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Jobcard":
                        SW.SWComSearch("Select distinct a.JobCardNo ,a.Qty from Tbl_CustomerScrapStock a where a.ItemCode='" + TxtJobPartNo.Text + "' AND a.Qty>0 ", "Jobcard", "a.JobCardNo", "a.Qty", this, "Where", "JobCard No", "Qty", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        if (CmbDcType.Text == "Customer")
                        {
                            SW.SWComSearch("select CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "Supplier")
                        {
                            SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd where PartyType in('Supplier','Both') ", "Customer", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "SubContractor")
                        {
                            SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd where PartyType in('SubContractor','Both') ", "Customer", "PartyCode", "PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "Both")
                        {
                            SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd where PartyType='Both'", "Customer", "PartyCode", "PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "Service Provider")
                        {
                            SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd where PartyType='Service Provider'", "Customer", "PartyCode", "PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "RetGrn":
                        if (cmbStockType.Text == "Returnable")
                        {
                            //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.UOM,b.CustomerPartNo from ViwItemStock A,Tbl_ItemHd b where a.ItemCode=b.ItemCode  and  a.ItemQty>0  and a.ItemCode not in (Select ItemCode from (Select Distinct partCode as itemCode from Tbl_BOMHd union all Select Distinct materialCode as ItemCode from Tbl_BOMDt where MaterialCode<>'') as a) and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select distinct a.GrnNo,a.GrnDate from RetGRNDCPend A where a.LocationCode='" + TxtLocCode.Text + "' and CustCode='" + TxtPartyCode.Text + "' ", "RetGrn", "a.GrnNo", "a.GrnDate", this, "where", "GRN No", "GRN Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Material":
                        if (TxtPoNo.Text == "")
                        {
                            if (cmbStockType.Text == "Item Stock")
                            {
                                //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.UOM,b.CustomerPartNo from ViwItemStock A,Tbl_ItemHd b where a.ItemCode=b.ItemCode  and  a.ItemQty>0  and a.ItemCode not in (Select ItemCode from (Select Distinct partCode as itemCode from Tbl_BOMHd union all Select Distinct materialCode as ItemCode from Tbl_BOMDt where MaterialCode<>'') as a) and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.UOM,b.CustomerPartNo from ViwItemStock A,Tbl_ItemHd b where a.ItemCode=b.ItemCode  and  a.ItemQty>0 and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbStockType.Text == "Customer Stock")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.UOM,a.CustomerPartNo from ViwCustStock A Where a.LocationCode='" + TxtLocCode.Text + "' and a.CustCode='" + txtCustCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");

                            }
                            else if (cmbStockType.Text == "Mould Stock")
                            {
                                //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.UOM,b.CustomerPartNo From ViwItemStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and b.SubGroup='MO' and  a.ItemQty>0  and a.ItemCode not in (Select ItemCode from (Select Distinct partCode as itemCode from Tbl_BOMHd union all Select Distinct materialCode as ItemCode from Tbl_BOMDt where MaterialCode<>'') as a) and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.UOM,b.CustomerPartNo From ViwItemStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and b.SubGroup='MO' and a.ItemQty>0 and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbStockType.Text == "FG Stock")
                            {
                                ///SW.SWComSearch("select distinct a.ItemCode,b.ItemName,a.Uom,b.CustomerPartNo From Tbl_FinalStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.Quantity>0  and a.ItemCode not in (Select ItemCode from (Select Distinct partCode as itemCode from Tbl_BOMHd union all Select Distinct materialCode as ItemCode from Tbl_BOMDt where MaterialCode<>'') as a) and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo From Tbl_FinalStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocCode.Text + "'", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbStockType.Text == "Supplier Rejection")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo From Tbl_PartyReturnStock a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.Qty>0 and a.LocationCode='" + TxtLocCode.Text + "' and a.PartyCode='" + TxtPartyCode.Text + "'", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbStockType.Text == "Customer Rejection") 
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo From Tbl_CustomerScrapStock a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.Qty>0 and a.LocationCode='" + TxtLocCode.Text + "' ", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbStockType.Text == "Part Stock") 
                            {
                                SW.SWComSearch(" select * from(select distinct a.Itemcode,b.ItemName,sum(a.Quantity)Quantity,a.UOM,a.JobcardNo from Tbl_Partstock a left join ViwItemAllDetails b on a.ItemCode=b.itemcode where a.Quantity>0 and a.LocationCode='" + TxtLocCode.Text + "'  group by a.Itemcode,b.ItemName,a.UOM,a.JobcardNo ) as a where 1=1", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Quantity", "Quantity", "a.UOM", "UOM", "a.JobcardNo", "Jobcard No", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.Uom,a.CustomerPartNo From Tbl_ItemHd a,Tbl_ServicePODt b where a.ItemCode=b.Itemcode  and b.ServicePoNo = '" + TxtPoNo.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Quantity", "Quantity", "a.Uom", "Uom", "a.JobcardNo", "Jobcard No", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (TxtPoNo.Text != "" && cmbStockType.Text == "Part Stock")
                        {
                            // newly added HEMADEVI A (Combine Normal FlowPrcess and Tool FlowpRocess)
                            if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                            {
                                SW.SWComSearch("select distinct a.Itemcode,a.RetItemName,a.Quantity,a.UOM,a.JobcardNo from ViwRetDcProject A where a.Quantity>0 and  a.ServicePoNo='" + TxtPoNo.Text + "'", "Material", "a.ItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Quantity", "Quantity", "a.UOM", "UOM", "a.JobcardNo", "Jobcard No", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch(" select distinct a.Itemcode,b.RetItemName,a.Quantity,a.UOM,a.JobcardNo from Tbl_Partstock a left join Tbl_FlowProcessDt b on a.ItemCode=b.RetItemCode left join Tbl_ServicePODt c on b.ItemCode=c.ItemCode where a.Quantity>0 and  c.ServicePoNo='" + TxtPoNo.Text + "'", "Material", "a.ItemCode", "b.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Quantity", "Quantity", "a.UOM", "UOM", "a.JobcardNo", "Jobcard No", "", "", "", "", "", 0, "");
                            }

                            }
                        else
                        {
                            SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.Uom,a.CustomerPartNo From Tbl_ItemHd a,Tbl_ServicePODt b where a.ItemCode=b.Itemcode  and b.ServicePoNo = '" + TxtPoNo.Text + "'", "Material", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Uom", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "UOM":
                        SW.SWComSearch("select UOMCode,UOMName From Tbl_UOM", "UOM", "UOMCode", "UOMName", this, "", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PrepareBy":
                        SW.SWComSearch("select distinct EmployeeCode ,EmployeeName  from Tbl_EmployeeMaster", "PrepareBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "VehNo":
                        SW.SWComSearch("select distinct VehicleNo from Tbl_RetDcHd", "VehNo", "VehicleNo", "", this, "Vehicle No", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "PONumber":
                        SW.SWComSearch("select a.ServicePoNo,a.ItemCode,b.ItemName,a.ServiceCode,c.ServiceName from Tbl_ServicePOHd d,Tbl_ServicePODt a left join Tbl_ItemHd b on a.ItemCode=b.ItemCode left join Tbl_Service c on a.ServiceCode=c.ServiceCode  where a.ServicePoNo=d.ServicePoNo and d.SupCode ='" + TxtPartyCode.Text + "'", "PONumber", "a.ServicePoNo", "a.ItemCode", this, "where", "Po No", "Item Code", "Desc", "b.ItemName", "Item Name", "a.ServiceCode", "Service Code", "c.ServiceName", "Service Name", "", "", "", "", "", 0, "");

                        break;
                    case "RCustomer":
                        if (cmbStockType.Text == "Customer Stock")
                        {
                            SW.SWComSearch("select Distinct a.CustCode,b.CustomerName from ViwCustStock  a,Tbl_customerht b  where a.CustCode=b.CustomerCode and a.LocationCode='" + TxtLocCode.Text + "'", "RCustomer", "a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;

                    case "Purpose":
                        SW.SWComSearch("select distinct Purpose from  Tbl_RetDcDt where Purpose<>''", "Purpose", "Purpose", "", this, "where", "Purpose", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Itemcode":
                        if (TxtSDCNo.Text != "")
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName  from  Tbl_RetdcDt  where  DcNo='" + TxtSDCNo.Text + "'", "Itemcode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                        SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_RetdcDt ", "Itemcode", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "RetDc":                        
                        TxtSDCNo.Text = FrmView.listvar;
                        break;
                    case "PrepareBy":
                        txtApprovedBy.Text = FrmView.listvar;
                        txtApprovedBy1.Text = FrmView.ListSubVar;
                        break;

                    case "RCustomer":
                        txtCustCode.Text = FrmView.listvar;
                        txtCustName.Text = FrmView.ListSubVar;

                        break;
                    case "Jobcard":
                        if (SW.SWGridCheckReaptedTwo(GrdBatch, FrmView.listvar, FrmView.ListSubVar, 0, 2))
                        {
                            GrdBatch.Rows.Add();
                           int  RowCount1 = GrdBatch.RowCount;
                           GrdBatch.Rows[RowCount1 - 2].Cells[0].Value = FrmView.listvar;
                            GrdBatch.Rows[RowCount1 - 2].Cells[2].Value = FrmView.ListSubVar;
                            //GrdBatch.Rows[RowCount - 2].Cells[2].Value = FrmViewNew.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This JobCard No is Already Exist");
                        }
                        break;
                    case "RetGrn":
                        TxtRetGRNNo.Text = FrmView.listvar;
                        TxtRetGRNDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                           DataSet DSM = new DataSet();
                           DSM = BL.SelectRetDc(FrmView.listvar, "RetGRN","");
                           GrdRetDc.Rows.Clear();
                           int row = DSM.Tables[0].Rows.Count;
                            if (row>0)
                            {
                                for(int i=0;i<row;i++)                
                                {
                                    GrdRetDc.Rows.Add();
                                    GrdRetDc.Rows[i].Cells[0].Value = DSM.Tables[0].Rows[i]["Itemcode"].ToString();
                                    GrdRetDc.Rows[i].Cells[2].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DSM.Tables[0].Rows[i]["Itemcode"].ToString());
                                    GrdRetDc.Rows[i].Cells[3].Value = "";
                                    GrdRetDc.Rows[i].Cells[4].Value = DSM.Tables[0].Rows[i]["Quantity"].ToString();
                                    GrdRetDc.Rows[i].Cells[5].Value = SW.SWGet_Name("uom", "ViwItemAllDetails", "ItemCode", DSM.Tables[0].Rows[i]["Itemcode"].ToString());
                                 //   GrdRetDc.Rows[i].Cells[2].Value = DSM.Tables[0].Rows[i]["SupplierName"].ToString();
                                }
                            }

                        break;


                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;
                    case "VehNo":
                        TxtVehicle5.Text = FrmView.listvar;
                        break;

                    case "Customer":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartyName.Text = FrmView.ListSubVar;
                        TxtReffNo.Focus();
                        GrdRetDc.Rows.Clear();
                        break;

                    case "Material":
                        int RowCount = GrdRetDc.RowCount;
                        if (cmbStockType.Text == "Part Stock")
                        {
                            if ((GrdRetDc.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReaptedTwo(GrdRetDc, FrmView.listvar, FrmView.ListSubVar3, 0,10))
                                {
                                    RowCount = GrdRetDc.RowCount;
                                    GrdRetDc.Rows.Add();
                                    GrdRetDc.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                   // GrdRetDc.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar4;
                                    GrdRetDc.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                    GrdRetDc.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                    GrdRetDc.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                    GrdRetDc.Rows[RowCount - 1].Cells[11].Value = FrmView.ListSubVar3;
                                    GrdRetDc.Rows[RowCount - 1].Cells[6].Selected = true;
                                    GrdRetDc.CurrentCell = GrdRetDc.Rows[RowCount - 1].Cells[4];
                                    
                                    string com = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                                    string JOBNo = Convert.ToString(FrmView.ListSubVar3);
                                    DataTable DT1 = new DataTable();
                                    DT1 = BL.MGRNselectRetDC(JOBNo, FrmView.listvar, FrmView.ListSubVar1, TxtLocCode.Text, Convert.ToString(com),"", FrmView.listvar, TxtMGrnno.Text);                                    
                                    foreach (DataRow dr in DT1.Rows)
                                    {                                    
                                        DtData3.Rows.Add(dr.ItemArray);
                                    }
                                    int row3 = DtData3.Rows.Count;

                                    if (row3 > 0)
                                    {
                                        GrdMGrnno.Rows.Fixed = 1;
                                        GrdMGrnno.DataSource = DtData3;
                                        SW.SWRowHeaderNoComp(GrdMGrnno);
                                        TxtMGrnno.Text = "";
                                        TxtMItemCode.Text = "";
                                        for (int i = 0; i < row3 + 1 - 1; i++)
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

                                }
                                else
                                {
                                    MessageBox.Show("This  Item Code are Already Exist", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReaptedTwo(GrdRetDc, FrmView.listvar, FrmView.ListSubVar3, 0, 10))
                                {
                                    GrdRetDc.CurrentRow.Cells[0].Value = FrmView.listvar;
                                   // GrdRetDc.CurrentRow.Cells[1].Value = FrmView.ListSubVar4;
                                    GrdRetDc.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                    GrdRetDc.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                    GrdRetDc.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                    GrdRetDc.CurrentRow.Cells[11].Value = FrmView.ListSubVar3;
                                    GrdRetDc.CurrentRow.Cells[6].Selected = true;
                                    GrdRetDc.CurrentCell = GrdRetDc.CurrentRow.Cells[4];

                                    string com = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                                    string JOBNo = Convert.ToString(FrmView.ListSubVar3);
                                    DataTable DT1 = new DataTable();
                                    DT1 = BL.MGRNselectRetDC(JOBNo, FrmView.listvar, FrmView.ListSubVar1, TxtLocCode.Text, Convert.ToString(com), "", FrmView.listvar, TxtMGrnno.Text);
                                    foreach (DataRow dr in DT1.Rows)
                                    {
                                        DtData3.Rows.Add(dr.ItemArray);
                                    }
                                    int row3 = DtData3.Rows.Count;

                                    if (row3 > 0)
                                    {
                                        GrdMGrnno.Rows.Fixed = 1;
                                        GrdMGrnno.DataSource = DtData3;
                                        SW.SWRowHeaderNoComp(GrdMGrnno);
                                        TxtMGrnno.Text = "";
                                        TxtMItemCode.Text = "";
                                        for (int i = 0; i < row3 + 1 - 1; i++)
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
                                }
                                else
                                {
                                    MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                                }
                            }
                        }
                        else
                        {
                            if ((GrdRetDc.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdRetDc, FrmView.listvar, 0))
                                {
                                    RowCount = GrdRetDc.RowCount;
                                    GrdRetDc.Rows.Add();
                                    GrdRetDc.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                    GrdRetDc.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar2;
                                    GrdRetDc.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                    GrdRetDc.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                    GrdRetDc.Rows[RowCount - 1].Cells[6].Selected = true;
                                    GrdRetDc.CurrentCell = GrdRetDc.Rows[RowCount - 1].Cells[4];
                                }
                                else
                                {
                                    MessageBox.Show("This  Item Code are Already Exist", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdRetDc, FrmView.listvar, 0))
                                {
                                    GrdRetDc.CurrentRow.Cells[0].Value = FrmView.listvar;
                                    GrdRetDc.CurrentRow.Cells[1].Value = FrmView.ListSubVar2;
                                    GrdRetDc.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                    GrdRetDc.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                                    //GrdRetDc.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                                    GrdRetDc.CurrentRow.Cells[6].Selected = true;
                                    GrdRetDc.CurrentCell = GrdRetDc.CurrentRow.Cells[4];
                                }
                                else
                                {
                                    MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                                }
                            }
                        }
                        break;

                    case "UOM":
                        RowCount = GrdRetDc.RowCount;
                        GrdRetDc.CurrentRow.Cells[5].Value = FrmView.listvar;
                        GrdRetDc.CurrentRow.Cells[7].Selected = true;
                        GrdRetDc.CurrentCell = GrdRetDc.CurrentRow.Cells[7];                  
                        break;

                    case "PONumber":
                        TxtPoNo.Text = FrmView.listvar;
                        break;

                    case "Purpose":
                        RowCount = GrdRetDc.RowCount;
                        GrdRetDc.CurrentRow.Cells[3].Value = FrmView.listvar;
                        break;
                    case "Itemcode":
                        txt1Code.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayHeaderTable(String Dc_No)
        {
            try
            {
                TxtPoNo.Visible = true;
                DataSet DS = new DataSet();
                DS = BL.SelectRetDc(Dc_No, "SelectHd","");
                if(DS.Tables[0].Rows.Count>0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DcDate"]) == "")
                    {
                        TxtDCDate.Text = "";
                    }
                    else
                    {
                        TxtDCDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DcDate"]).ToString("dd/MM/yyyy");
                    }
                    CmbDcType.Text = DS.Tables[0].Rows[0]["DcType"].ToString();
                    CmbDesMode.Text = DS.Tables[0].Rows[0]["DespatchMode"].ToString();
                    TxtPartyCode.Text = DS.Tables[0].Rows[0]["SupplierCode"].ToString();
                    TxtPartyName.Text = DS.Tables[0].Rows[0]["SupplierName"].ToString();
                    TxtReffNo.Text = DS.Tables[0].Rows[0]["ReffNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ReffDate"]) == "")
                    {
                        TxtReffDate.Text = "";
                    }
                    else
                    {
                        TxtReffDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ReffDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtCustDcNo.Text = DS.Tables[0].Rows[0]["Customerdcno"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["customerdate"]) == "")
                    {
                        TxtCustDcDt.Text = "";
                    }
                    else
                    {
                        TxtCustDcDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["customerdate"]).ToString("dd/MM/yyyy");
                    }
                    
                    CmbType.Text = DS.Tables[0].Rows[0]["Type"].ToString();
                    TxtLocCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");
                    cmbStockType.Text = DS.Tables[0].Rows[0]["StockType"].ToString();
                    TxtRetGRNNo.Text = DS.Tables[0].Rows[0]["RetGrnNo"].ToString();
                    TxtVehicle.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    CmbBillType.Text = DS.Tables[0].Rows[0]["BillType"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["RetGrnDate"]) == "")
                    {
                        TxtRetGRNDate.Text = "";
                    }
                    else
                    {
                        TxtRetGRNDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["RetGrnDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtPoNo.Text = DS.Tables[0].Rows[0]["PoNo"].ToString();
                    txtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    txtApprovedBy1.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                    txtPreparedBy.Text = DS.Tables[0].Rows[0]["preparedBy"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    txtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayJobCard(String Dc_No)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRetDc(Dc_No, "SelectJobCard","");
                FillInnerGridJobcard(DtData2, "DtData2");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayMGrnno(String Dc_No)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRetDc(Dc_No, "SelectMGRNNO","");
                //GrdMGrnno.Rows.Fixed = 1;
                //GrdMGrnno.DataSource = DS;
                //SW.SWRowHeaderNoComp(GrdMGrnno);
                DtData3 = DS.Tables[0]; 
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
       
        public void DisplayDtTable(String Dc_No)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRetDc(Dc_No, "SelectDt","");
                int row = DS.Tables[0].Rows.Count;
                if (row>0)
                {
                    GrdRetDc.Rows.Clear();
                    for(int i=0;i<row;i++)
                    {
                        GrdRetDc.Rows.Add();                       
                        GrdRetDc.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        string StockType = SW.SWGet_Name("StockType", "Tbl_RetDcHd", "DcNo", Dc_No);
                        if (StockType != "Sample")
                        {
                            GrdRetDc.Rows[i].Cells[1].Value = SW.SWGetTblFld("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GrdRetDc.Rows[i].Cells[2].Value = SW.SWGetTblFld("ItemName", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        }
                        else
                        {
                            GrdRetDc.Rows[i].Cells[1].Value = SW.SWGetTblFld("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GrdRetDc.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        }
                        GrdRetDc.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Purpose"].ToString();
                        GrdRetDc.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                       
                        GrdRetDc.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        if (Convert.ToDouble(DS.Tables[0].Rows[i]["DcType"]).ToString() == "1")
                        {
                            GrdRetDc.Rows[i].Cells[6].Value = true;
                        }
                        else
                        {
                            GrdRetDc.Rows[i].Cells[6].Value = false;
                        }

                        GrdRetDc.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ReturnType"].ToString();
                        GrdRetDc.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdRetDc.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["ReuseItem"].ToString();
                        GrdRetDc.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRetDcNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDCNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_RetDcHd", "DcNo", TxtLocCode.Text+""+ TxtDCNo.Text + "/" + TxtAccYear.Text,"LocationCode",TxtLocCode.Text) == false)
                        {
                            TxtDCNo.Text = "";
                            TxtDCNo.Focus();
                        }
                    }
                }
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
       
        private void TxtRetDcDate_Enter(object sender, EventArgs e)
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
       
        private void TxtRetDcDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                e.Handled = true;
                        //int keyascii = 0;
                        //keyascii = Convert.ToInt32(e.KeyChar);
                        //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                        //{
                        //    if (SW.SWDateChar(keyascii) != 0)
                        //    {
                        //        e.Handled = true;
                        //        SW.SWDate(keyascii, TxtDCDate);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRetDcDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDCDate.Text.Length < 10)
                {
                    SW.IsDate(TxtDCDate.Text);
                    TxtDCDate.Clear();
                    TxtDCDate.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void CmbDcType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPoNo.Clear();
                GrdRetDc.Rows.Clear();
                //CmbDesMode.Items.Clear();
                TxtRemarks.Clear();
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartyCode.Text = "";
                    TxtPartyName.Text = "";
                   }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void CmbDcType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void CmbDesMode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtPartyCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbDcType.Text == "")
                    {
                        MessageBox.Show("Please select the Party Type");
                        CmbDcType.Focus();
                    }
                    else
                    {
                        SW.VisibleF1Hlp(LblS5, LblHelp, 0);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtPartyCode_Leave(object sender, EventArgs e)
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
       
        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtReffDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }
       
        private void TxtReffDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtReffDate);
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
                      
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDCDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtReffDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdRetDc_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdRetDc.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbBillType.Text == "")
                    {
                        MessageBox.Show("Please Select the Bill Type ", SW.strCompanyName);
                        return;
                    }
                    if (CmbBillType.Text == "Billable" && TxtPoNo.Text == "")
                    {
                        MessageBox.Show("Please Select the Po No ", SW.strCompanyName);
                        TxtPoNo.Focus();
                        return;
                    }
                    else
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                }
                if (GrdRetDc.CurrentCell.ColumnIndex == 5)
                {                  
                        Callsearch("UOM");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    
                }
                if (GrdRetDc.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("Purpose");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdRetDc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Double IssQty = 0, OldQty = 0, StkQty = 0;
                if (cmbStockType.Text != "Sample")
                {
                     
                    if (GrdRetDc.CurrentCell.ColumnIndex == 3 || GrdRetDc.CurrentCell.ColumnIndex == 4 || GrdRetDc.CurrentCell.ColumnIndex == 5)
                    {
                        for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                        {
                             string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                             string Jobcardno = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);
                           
                            if (TxtPoNo.Text != "")
                            {
                                StkQty = ChkStock1(Itemcode);
                                StkQty = ChkStock(Itemcode, Jobcardno);
                            }
                            else
                            {
                                StkQty = ChkStock(Itemcode, Jobcardno);
                            }

                            IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                            OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));
                            if (cmbStockType.Text == "Part Stock")
                            {
                                OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "jobcardno", Jobcardno));
                            }
                            if (TxtPoNo.Text != "")
                            {
                                if (IssQty > (StkQty + OldQty))
                                {
                                    MessageBox.Show("Pending Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    GrdRetDc.Rows[i].Cells[3].Value = "0.0";
                                    return;
                                }
                            }
                            else
                            {
                                if (IssQty > (StkQty + OldQty))
                                {
                                    MessageBox.Show("Available Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    GrdRetDc.Rows[i].Cells[3].Value = "0.0";
                                    return;
                                }
                            }
                        }
                    }
                }
                if (GrdRetDc.CurrentCell.ColumnIndex == 7)
                {
                    for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                    {
                        string TypeReuse = Convert.ToString(GrdRetDc.Rows[i].Cells[7].Value);

                        if (TypeReuse == "Reusable")
                        {
                            GrdRetDc.Columns[9].Visible = true;

                            string a = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                            string b = a.Substring(0, 2);
                            if (b == "TO")
                            {
                                //IncNo = SW.SWGetMaxCode("Tbl_RetDcDt", "ReuseItem", "ItemCode", "", "", Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value));

                                // //String Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value) + "-" + TmprevInc;
                                // GrdRetDc.CurrentRow.Cells[8].Value = Convert.ToString(Itemcode);

                                int SINo1;
                                DataTable dt = new DataTable();
                                dt = BL.DeleteRetDC(Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value), "MAXTOOL","");
                                int row = dt.Rows.Count;
                                if (row > 0)
                                {
                                    SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
                                }
                                else
                                {
                                    SINo1 = 1;
                                }
                                String Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                                String TmprevInc = "R" + string.Format("{0:D3}", SINo1);
                                GrdRetDc.CurrentRow.Cells[9].Value = Itemcode + "-" + TmprevInc;

                            }

                        }
                        else
                        {
                            GrdRetDc.Columns[9].Visible = false;
                            GrdRetDc.CurrentRow.Cells[9].Value = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                        }
                    }
                }

                if (GrdRetDc.CurrentCell.ColumnIndex == 0 || GrdRetDc.CurrentCell.ColumnIndex == 5)
                {
                    LblHelp1.Visible = true;
                }
                LblInsRow.Visible = true;
                if (GrdRetDc.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdRetDc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Double StkQty = 0;
                LblHelp1.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;

                if (cmbStockType.Text != "Sample")
                {
                    Double IssQty = 0, OldQty = 0;
                    if (GrdRetDc.CurrentCell.ColumnIndex == 3 || GrdRetDc.CurrentCell.ColumnIndex == 4 || GrdRetDc.CurrentCell.ColumnIndex == 5)
                    {
                        for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                        {
                            string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                            string jobcardno = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);
                            //string Quantity = Convert.ToString(GrdRetDc.Rows[i].Cells[3].Value);
                       
                            if (TxtPoNo.Text != "")
                            {
                                 StkQty = ChkStock1(Itemcode);
                                 StkQty = ChkStock(Itemcode, jobcardno);
                            }
                            else
                            {
                                StkQty = ChkStock(Itemcode, jobcardno);
                            }

                            IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                            OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));

                              if (cmbStockType.Text == "Part Stock")
                            {
                                OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "jobcardno", jobcardno));
                            }
                            if (TxtPoNo.Text != "")
                            {
                                if (IssQty > (StkQty + OldQty))
                                {
                                    MessageBox.Show("Pending Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    GrdRetDc.Rows[i].Cells[3].Value = "0.0";
                                    return;
                                }
                            }
                            else
                            {
                                if (IssQty > (StkQty + OldQty))
                                {
                                    MessageBox.Show("Available Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    GrdRetDc.Rows[i].Cells[3].Value = "0.0";
                                    return;
                                }
                            }
                        }
                    }
                }
                //else if (TxtPoNo.Text != "")
                //{
                //    Double IssQty = 0, OldQty = 0;
                //    if (GrdRetDc.CurrentCell.ColumnIndex == 2 || GrdRetDc.CurrentCell.ColumnIndex == 3 || GrdRetDc.CurrentCell.ColumnIndex == 4)
                //    {
                //        for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                //        {
                //            string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                //            Double StkQty = ChkStock1(Itemcode);

                //            IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[3].Value);
                //            OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));

                //            if (IssQty > (StkQty + OldQty))
                //            {
                //                MessageBox.Show("Pending Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //                GrdRetDc.Rows[i].Cells[3].Value = "0.0";
                //                return;
                //            }
                //        }
                //    }
                //}
                //if (GrdRetDc.CurrentCell.ColumnIndex == 6)
                //{
                //    for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                //    {
                //        string TypeReuse = Convert.ToString(GrdRetDc.Rows[i].Cells[6].Value);

                //        if (TypeReuse == "Reusable")
                //        {
                //            GrdRetDc.Columns[8].Visible = true;

                //            string a = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                //            string b = a.Substring(0, 2);
                //            if (b == "TO")
                //            {
                //                //IncNo = SW.SWGetMaxCode("Tbl_RetDcDt", "ReuseItem", "ItemCode", "", "", Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value));

                //                // //String Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value) + "-" + TmprevInc;
                //                // GrdRetDc.CurrentRow.Cells[8].Value = Convert.ToString(Itemcode);

                //                int SINo1;
                //                DataTable dt = new DataTable();
                //                dt = BL.DeleteRetDC(Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value), "MAXTOOL");
                //                int row = dt.Rows.Count;
                //                if (row > 0)
                //                {
                //                    SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
                //                }
                //                else
                //                {
                //                    SINo1 = 1;
                //                }
                //                String Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                //                String TmprevInc = "R" + string.Format("{0:D3}", SINo1);
                //                GrdRetDc.CurrentRow.Cells[8].Value = Itemcode + "-" + TmprevInc;

                //            }

                //        }
                //        else
                //        {
                //            GrdRetDc.Columns[8].Visible = false;
                //            GrdRetDc.CurrentRow.Cells[8].Value = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdRetDc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                Double StkQty = 0;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRetDc, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {


                    if (GrdRetDc.CurrentCell.ColumnIndex == 3 || GrdRetDc.CurrentCell.ColumnIndex == 4 || GrdRetDc.CurrentCell.ColumnIndex == 5)
                    {
                        if (cmbStockType.Text != "Sample" || cmbStockType.Text != "Returnable")
                        {
                            Double IssQty = 0, OldQty = 0;
                            for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                            {
                                string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                                string jobcardno = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);
                                if (TxtPoNo.Text != "")
                                {
                                    StkQty = ChkStock1(Itemcode);
                                    StkQty = ChkStock(Itemcode, jobcardno);
                                }
                                else
                                {
                                    StkQty = ChkStock(Itemcode, jobcardno);
                                }

                                IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                                OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));
                                if (cmbStockType.Text == "Part Stock")
                                {
                                    OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "jobcardno", jobcardno));
                                }
                                if (IssQty > (StkQty + OldQty))
                                {
                                    MessageBox.Show("Available Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    GrdRetDc.Rows[i].Cells[4].Value = "0.0";
                                    return;
                                }
                            }
                        }
                    }

                    if (GrdRetDc.CurrentCell.ColumnIndex == 0)
                    {
                        if (CmbBillType.Text == "")
                        {
                            MessageBox.Show("Please Select the Bill Type ", SW.strCompanyName);
                            return;
                        }
                        if (CmbBillType.Text == "Billable" && TxtPoNo.Text == "")
                        {
                            MessageBox.Show("Please Select the Po No ", SW.strCompanyName);
                            TxtPoNo.Focus();
                            return;
                        }
                        else
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                            FrmV.Show(this);
                        }

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    if (GrdRetDc.CurrentCell.ColumnIndex == 5)
                    {
                         Callsearch("UOM");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                            FrmV.Show(this);
                     
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    if (GrdRetDc.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Purpose");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdRetDc.RowCount > 1)
                    {
                        SW.STRowDelete(GrdRetDc);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRetDc.Rows.Insert(GrdRetDc.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRetDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDcType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii != 38 && ascii != 40)
                    {
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDesMode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartyName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtReffNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtReffNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("ReffNo", "Tbl_RetDcHd", "SupplierCode", TxtPartyCode.Text, "AccYear", TxtAccYear.Text, "ReffNo", TxtReffNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This Refferance No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtReffNo.Clear();
                                TxtReffNo.Focus();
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

        private void GrdRetDc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GrdRetDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmRetDc_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Returnable DC");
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReffDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Reference Date", Convert.ToDateTime(TxtDCDate.Text), Convert.ToDateTime(TxtReffDate.Text), "DC Date") == false)
                    {
                        TxtReffDate.Text = "";
                        TxtReffDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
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

        private void frmRetDc_Activated(object sender, EventArgs e)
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_RetDcHd", "DcNo", TxtDCNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        if (SW.ChkReverseData("This DC No", "Tbl_GateOutwardDt", "TransNo", TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text, "Type", RetDc, "Gate OutWard") == false)
                        {
                            return;
                        }
                        if (cmbStockType.Text != "Returnable")
                        {
                            if (SW.ChkReverseData("This DC No", "Tbl_RetGrnHd", "RetDcNo", TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text, "", "", "GRN For Returnable DC") == false)
                            {
                                return;
                            }
                        }
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdRetDc))
                    {
                        if (SW.ChkReverseData("This DC No", "Tbl_GateOutwardDt", "TransNo", TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text, "Type", RetDc, "Gate OutWard"))
                        {
                            if (StockChecking() == false)
                            {
                                return;
                            }

                            if (cmbStockType.Text == "Customer Rejection")
                            {
                                if (ChkInnerGridQty(DtData2) == false)
                                {
                                    return;
                                }
                            }
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {

                                if (StrAction == "Save")
                                {
                                    IncNo = SW.SWGetMaxCode("Tbl_RetDcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                                    TxtDCNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                                }

                                ChangeRecord(StrAction);
                                AutoComplete();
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

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string Quantity, JobCardNo, RetItmeCode;
            Double RecQty = 0, DcQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdRetDc.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value) > 0)
                    {
                        DcQty = 0;
                        RetItmeCode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                        Quantity = Convert.ToString(GrdRetDc.Rows[i].Cells[4].Value);

                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value)))
                            {
                                DcQty = Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (DcQty == 0)
                        {
                            MessageBox.Show("Jobcard Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        DcQty = 0;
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


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Returnable DC");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdRetDc.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    if (BtnSubmit.Text == "&Submit")
                    {
                        CmbDcType.Enabled = true;
                    }
                    else
                    {
                        CmbDcType.Enabled = false;
                    }
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    DTP2.Value = DateTime.Now;
                    cmbStockType.SelectedIndex = -1;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    CodeGen();
                    TxtPoNo.Visible = false;
                    GrdRetDc.Columns[11].Visible = false;
                    label6.Visible = false;
                    txtPreparedBy.Text = MdlAuto.StrUserName;
                  //  FillGrid();
                   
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
                TxtSDCNo.Clear();
                txt1Code.Clear();
                FillGrid1();
                txt1Code.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }                     
        }

        private void TxtSDCNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RetDc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDCNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDCNo, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDCNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RetDc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RetDc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDCNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDCNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (TxtSDCNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectRetDc(FrmView.listvar, "Textchanged","");
                    GrdOperation.DataSource = DS.Tables[0];
                    //int row = DS.Tables[0].Rows.Count;
                    //if (row>0)
                    //{
                    //    for(int i=0;i<row;i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DcNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Returnable DC");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value);

                        TxtDCNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value);
                        string[] no = sp.Split('/');
                        TxtDCNo.Text = no[0].Substring(no[0].Length - 5, 5);

                        TxtAccYear.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value));
                        DisplayMGrnno(Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value));
                        TbReturn.SelectedTab = Add;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbDcType.Enabled = true;
                        }
                        else
                        {
                            CmbDcType.Enabled = false;
                        }
                        SW.SWFormButtonStatus(this, "Update");
                        TbReturn.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";

                        SW.SetFunctionalrights("Stores", "Returnable DC");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This DC No", "Tbl_GateOutwardDt", "TransNo", Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value), "Type", RetDc, "Gate OutWard"))
                        {
                            if (SW.ChkReverseData("This DC No", "Tbl_RetGrnHd", "RetDcNo", Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value), "", "", "GRN For Returnable DC") == true)
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteRetDC(Convert.ToString(GrdOperation.CurrentRow.Cells["DcNo"].Value), "Delete","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSDCNo.Clear();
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
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbReturn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbReturn.SelectedTab.Text == "Edit")
                {
                    GrdRetDc.Rows.Clear();
                    SW.SWCntrlsClear(this);                    
                    StrAction = "Save";
                    FillGrid();
                    if (BtnSubmit.Text == "&Submit")
                    {
                        CmbDcType.Enabled = true;
                    }
                    else
                    {
                        CmbDcType.Enabled = false;
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");                   
                   
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdRetDc.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                        CodeGen();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbDcType.Enabled = true;
                        }
                        else
                        {
                            CmbDcType.Enabled = false;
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

        private void GrdRetDc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdRetDc.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbBillType.Text == "")
                    {
                        MessageBox.Show("Please Select the Bill Type ", SW.strCompanyName);
                        return;
                    }
                   
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            if (CmbBillType.Text == "Billable" && TxtPoNo.Text == "")
                            {
                                MessageBox.Show("Please Select the Po No ", SW.strCompanyName);
                                TxtPoNo.Focus();
                                return;
                            }
                            else
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                                FrmV.Show(this);
                            }
                        }
                        if (GrdRetDc.CurrentCell.ColumnIndex == 5)
                        {
                            Callsearch("UOM");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                            FrmV.Show(this);
                        }
                        if (GrdRetDc.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("Purpose");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                            FrmV.Show(this);
                        }
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmbItemCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        private Double ChkStock(String MatCode, String Jobcardno)
        {
            SqlConnection con;
            String qry = null;
            double StkQty = 0;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();
            if (cmbStockType.Text == "FG Stock")
            {                
                qry = "Select Sum(Quantity)as Quantity From Tbl_FinalStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Round(Quantity,0)>0";
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "Tbl_FinalStock");
            }
            else if (cmbStockType.Text == "Part Stock")
            {
                qry = "Select Sum(Quantity)as Quantity From Tbl_PartStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and jobcardno='"+Jobcardno+"' and Round(Quantity,0)>0";
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "Tbl_PartStock");
            }
            else if (cmbStockType.Text == "Customer Stock")
            {
                qry = "Select Sum(Quantity)as Quantity From ViwCustStock where CustCode='" + txtCustCode.Text + "' and  LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Round(Quantity,0)>0";
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "ViwCustStock");
            }
            else if (cmbStockType.Text == "Supplier Rejection")
            {
                qry = "Select Sum(Qty)as Quantity From Tbl_PartyReturnStock where LocationCode='" + TxtLocCode.Text + "' and PartyCode='" + TxtPartyCode.Text + "' and ItemCode='" + MatCode + "' and Round(Qty,0)>0";
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "Tbl_PartyReturnStock");
            }
            else if (cmbStockType.Text == "Customer Rejection")
            {
                qry = "Select Sum(Qty)as Quantity From Tbl_CustomerScrapStock where LocationCode='" + TxtLocCode.Text + "'and ItemCode='" + MatCode + "' and Round(Qty,0)>0";
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "Tbl_CustomerScrapStock");
            }
            //else if (cmbStockType.Text == "Returnable")
            //{
            //    qry = "Select Sum(Quantity)as Quantity From RetGRNDCPend where CustCode='" + TxtPartyCode.Text + "' and  LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Round(Quantity,0)>0";
            //    SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
            //    SDA.Fill(DS, "RetGRNDCPend");
            //}
            else
            {
                
                //qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Round(Quantity,0)>0";
                qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Quantity > 0";
                
                SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                SDA.Fill(DS, "Tbl_ItemStock");
            }
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["Quantity"] == DBNull.Value)
                {
                    StkQty = 0;
                }
                else
                {
                    StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Quantity"].ToString());
                }
            }
            return StkQty;
        }

        private Double ChkStock1(String MatCode)
        {
            SqlConnection con;
            String qry = null;
            double StkQty = 0;
            con = SW.SwotConnection();
            DataSet DS = new DataSet();

            String a = SW.SWGet_Name("ChkOpen", "Tbl_ServicePOHd", "ServicePoNo", TxtPoNo.Text);
             //String b = SW.SWGet_NameTwo("Quantity", "ViwRetDcPO", "PONO", TxtPoNo, "ItemCode", "1");
             if (cmbStockType.Text == "Item Stock")
             {
                 if (a == "0")
                 {
                     qry = "Select Quantity as Quantity from ViwRetDcPO where ItemCode='" + MatCode + "' and PONO ='" + TxtPoNo.Text + "' and Quantity > 0";
                     SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                     SDA.Fill(DS, "ViwRetDcPO");

                 }
                 else if (a == "1")
                 {
                     qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Quantity > 0";
                     SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                     SDA.Fill(DS, "Tbl_ItemStock");
                 }
                 
             }
             else
             {
                 if (a == "0")
                 {
                     qry = "Select Quantity as Quantity from ViwRetDcPO where ItemCode='" + MatCode + "' and PONO ='" + TxtPoNo.Text + "' and Quantity > 0";
                     SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                     SDA.Fill(DS, "ViwRetDcPO");

                 }
                 else if (a == "1")
                 {
                     qry = "Select Sum(Quantity)as Quantity From Tbl_ItemStock where LocationCode='" + TxtLocCode.Text + "' and ItemCode='" + MatCode + "' and Quantity > 0";
                     SqlDataAdapter SDA = new SqlDataAdapter(qry, con);
                     SDA.Fill(DS, "Tbl_ItemStock");
                 }
                
             }
                
            
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["Quantity"] == DBNull.Value)
                {
                    StkQty = 0;
                }
                else
                {
                    StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["Quantity"].ToString());
                }
            }
            return StkQty;
        }
        private void GrdRetDc_Validated(object sender, EventArgs e)
        {
            try
            {
                Double StkQty = 0;
                if (cmbStockType.Text != "Sample")
                {
                    Double IssQty = 0, OldQty = 0;
                    for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                    {
                        string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                        string Jobcardno = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);
                        if (TxtPoNo.Text != "")
                        {
                            StkQty = ChkStock1(Itemcode);
                            StkQty = ChkStock(Itemcode, Jobcardno);
                        }
                        else
                        {
                            StkQty = ChkStock(Itemcode, Jobcardno);
                        }

                        IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                        OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));
                        if (cmbStockType.Text == "Part Stock")
                        {
                            OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "jobcardno", Jobcardno));
                        }
                        if (IssQty > (StkQty + OldQty))
                        {
                            MessageBox.Show("Available Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdRetDc.Rows[i].Cells[4].Value = "0.0";
                            return;
                        }
                    }
                }
                if (GrdRetDc.CurrentCell.ColumnIndex == 0 || GrdRetDc.CurrentCell.ColumnIndex == 5)
                {
                    LblHelp1.Visible = true;
                }
                LblInsRow.Visible = true;
                if (GrdRetDc.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool StockChecking()
        {
            bool ChkFlag = true;
            double IssQty = 0, OldQty = 0, StkQty = 0;
            if (cmbStockType.Text != "Sample")
            {
                for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                {
                    string Itemcode = Convert.ToString(GrdRetDc.Rows[i].Cells[0].Value);
                    string jobcardno = Convert.ToString(GrdRetDc.Rows[i].Cells[11].Value);
                    if (TxtPoNo.Text != "")
                    {
                        StkQty = ChkStock1(Itemcode);
                        StkQty = ChkStock(Itemcode, jobcardno);
                    }
                    else
                    {
                        StkQty = ChkStock(Itemcode, jobcardno);
                    }

                    IssQty = Convert.ToDouble(GrdRetDc.Rows[i].Cells[4].Value);
                    OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "", ""));
                    if (cmbStockType.Text == "Part Stock")
                    {
                        OldQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_RetDcDt", "DcNo", TxtLocCode.Text + "" + TxtDCNo.Text + "/" + TxtAccYear.Text, "ItemCode", Itemcode, "jobcardno", jobcardno));
                    }
                    if (IssQty > (StkQty + OldQty))
                    {
                        MessageBox.Show("Available Stock Is::" + (StkQty + OldQty), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdRetDc.Rows[i].Cells[4].Value = "0.0";
                        ChkFlag = false;
                    }
                }
            }
            return ChkFlag;
        }

        private void cmbStockType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdRetDc.Columns[10].Visible = false;
            for (int i = 0; i < GrdRetDc.RowCount; i++)
            {
                if (cmbStockType.Text != "Sample")
                {
                    GrdRetDc.Rows[i].Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRetDc.Rows[i].Cells[2].ReadOnly = false;
                }
            }
            if (cmbStockType.Text == "Returnable")
            {
                TxtRetGRNNo.Enabled = true;
                TxtRetGRNNo.BackColor = Color.White;
                GrdRetDc.Columns[6].Visible = false;
            }
            else
            {
                TxtRetGRNNo.Enabled = false;
                TxtRetGRNNo.BackColor = Color.LightGray;
                GrdRetDc.Columns[6].Visible = true;
            }
            if (cmbStockType.Text == "Customer Rejection")
            {
                GrdRetDc.Columns[10].Visible = true;

            }
            if (cmbStockType.Text == "Part Stock")
            {
                GrdRetDc.Columns[11].Visible = true;
            }
            else
            {
                GrdRetDc.Columns[10].Visible = false;

            }
            if (cmbStockType.Text == "Customer Stock")
            {
                txtCustCode.Clear();
                txtCustName.Clear();
                txtCustCode.Visible = true;
                txtCustName.Visible = true;
                LblCust.Visible = true;
            }
            else
            {
                txtCustCode.Clear();
                txtCustName.Clear();
                txtCustCode.Visible = false;
                txtCustName.Visible = false;
                LblCust.Visible = false;
            }
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }
        private void MainVisibleStatus(String Status)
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
        private void FillInnerGridJobcard(DataTable DataTab2, String st)
        {
            try
            {
                Boolean innerfill = true;
                if (Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value) != String.Empty)
                {
                    String str = null;
                    str = DtData2.ToString();
                    if (st == "DtData2")
                    {
                        GrdBatch.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        if (intj > 0)
                        {
                            for (inti = 0; inti <= intj - 1; inti++)
                            {
                                if ((DtData2.Rows[inti]["DCNo"].ToString() == (TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text)) &&
                                    (DtData2.Rows[inti]["PartCode"].ToString() == TxtJobPartNo.Text))
                                {
                                    GrdBatch.Rows.Add();
                                    GrdBatch.Rows[intr].Cells[0].Value = DtData2.Rows[inti]["JobCardNo"].ToString();
                                    GrdBatch.Rows[intr].Cells[1].Value = DtData2.Rows[inti]["Qty"].ToString();
                                    //GrdTray1.Rows[intr].Cells[2].Value = DtData7.Rows[inti]["Qty"].ToString();
                                    intr += 1;
                                    innerfill = false;

                                }
                            }
                        }
                        if (innerfill == true)
                        {
                            //DataSet DS = new DataSet();
                            //DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtOpPartNo.Text, "", "", TxtSCPoNo.Text, "", Dtcheck);
                            //if (DS.Tables[0].Rows.Count > 0)
                            //{
                            //    for (inti = 0; inti < DS.Tables[0].Rows.Count; inti++)
                            //    {
                            //        GrdOperation.Rows.Add();
                            //        GrdOperation.Rows[intr].Cells[0].Value = DS.Tables[0].Rows[inti]["OperationCode"].ToString();
                            //        GrdOperation.Rows[intr].Cells[1].Value = DS.Tables[0].Rows[inti]["OperationName"].ToString();
                            //        GrdOperation.Rows[intr].Cells[2].Value = DS.Tables[0].Rows[inti]["Rate"].ToString();
                            //        intr += 1;
                            //    }

                            //}
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetDc_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdRetDc.CurrentCell.ColumnIndex == 10)
                    {

                        if (Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value) != "")
                            {
                                GrdBatch.Rows.Clear();
                                MainVisibleStatus("Disable");

                                TxtJobDcNo.Text = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                                TxtJobPartNo.Text=Convert.ToString(GrdRetDc.Rows[GrdRetDc.CurrentRow.Index].Cells[0].Value);
                                 TxtJobQty.Text = Convert.ToString(GrdRetDc.Rows[GrdRetDc.CurrentRow.Index].Cells[4].Value);
                                int row = GrdRetDc.CurrentRow.Index + 1;
                                GrpJobCard.Left = (this.Width / 2) - (GrpJobCard.Width / 2);
                                GrpJobCard.Top = (this.Height / 3) - (GrpJobCard.Height / 3);
                                if (DtData2.Rows.Count >= 1)
                                {
                                    int j = 0;
                                    j = DtData2.Rows.Count;
                                    if ((j > 0))
                                    {
                                        while ((j > 0))
                                        {
                                            if ((DtData2.Rows[j - 1]["DCNo"].ToString() == TxtJobDcNo.Text &&
                                                DtData2.Rows[j - 1]["PartCode"].ToString() == TxtJobPartNo.Text))
                                            {
                                                 
                                                FillInnerGridJobcard(DtData2, "DtData2");
                                                j -= DtData2.Rows.Count;
                                            }
                                            j -= 1;
                                        }
                                    }
                                                                       
                                }
                                MainVisibleStatus("Disable");
                                GrpJobCard.Visible = true;
                                GrpJobCard.BringToFront();
                            }
                        


                    }
        }

        private void TxtRetGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (cmbStockType.Text == "Returnable")
                    {
                        Callsearch("RetGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (cmbStockType.Text == "Returnable")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("RetGrn");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (cmbStockType.Text == "Returnable")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("RetGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVehicle_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("VehNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVehicle_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void GrdRetDc_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdRetDc.CurrentCell.ColumnIndex == 7)
            {
                for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                {
                    string TypeReuse = Convert.ToString(GrdRetDc.Rows[i].Cells[7].Value);

                    if (TypeReuse == "Reusable")
                    {
                        GrdRetDc.Columns[9].Visible = true;

                        string a = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                        string b = a.Substring(0, 2);
                        if (b == "TO")
                        {
                            string Itemcode = "", TmprevInc = "";
                            int SINo1, RuningNo;
                            DataTable dt = new DataTable();
                            dt = BL.DeleteRetDC(Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value), "MAXTOOL","");
                            int row = dt.Rows.Count;
                            if (row > 0)
                            {
                                string StartPrefix = "";
                                // string RuningNo = "";
                                int increment = Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
                                if (increment == 1)
                                {
                                    SINo1 = 1;
                                }
                                else
                                {
                                    SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
                                }
                                Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                                //RuningNo = Convert.ToInt32(Itemcode.Substring(Itemcode.Length - 3, 3));
                                StartPrefix = Itemcode.Substring(Convert.ToInt32(Itemcode.Length.ToString()) - 4, 1);
                                if (StartPrefix == "R")
                                {
                                    Itemcode = Itemcode.Substring(0, Convert.ToInt32(Itemcode.Length.ToString()) - 4);
                                    RuningNo = Convert.ToInt32(Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value).Substring(Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value).Length - 3, 3));
                                    TmprevInc = "R" + string.Format("{0:D3}", SINo1 + RuningNo);
                                }
                                else
                                {
                                    TmprevInc = "R" + string.Format("{0:D3}", SINo1);
                                }
                            }
                            else
                            {
                                SINo1 = 1;

                                Itemcode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                                TmprevInc = "R" + string.Format("{0:D3}", SINo1);
                            }
                            GrdRetDc.CurrentRow.Cells[9].Value = Itemcode + "-" + TmprevInc;

                        }

                    }
                    else
                    {
                        GrdRetDc.Columns[9].Visible = false;
                        GrdRetDc.CurrentRow.Cells[9].Value = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                    }
                }
            }



            if (GrdRetDc.CurrentCell.ColumnIndex == 12)
            {
                for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
                {
                    (GrdRetDc.Rows[i].Cells[13].Value) = Convert.ToDouble(Convert.ToString(GrdRetDc.Rows[i].Cells[4].Value)) * Convert.ToDouble(Convert.ToString(GrdRetDc.Rows[i].Cells[12].Value));

                    string tariff = SW.SWGet_Name("TariffNo", "tbl_itemhd", "itemcode", Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value));

                    string taxcode = SW.SWGet_Name("Taxcode", "tbl_tariff", "tariffcode", tariff);

                    string percentage = SW.SWGet_Name("percentage", "tbl_taxmaster", "taxcode", taxcode);

                    GrdRetDc.CurrentRow.Cells[14].Value = percentage;



                    SubTotal();
                }
            }
        }


        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount, _Amount1, _Rate1;
            _Amount = 0; _Rate1 = 0; _Amount1 = 0;
            double GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST, _PFPer, _PFAmt, Freightper, FreightAmount, FreightAmount1, _PFAmt1;
            _Amount = 0; GST = 0.00;
            GST1 = 0.00; _Tax = 0.00; _Net = 0.00; _TotTax = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00;
            _PFPer = 0.00; _PFAmt = 0.00; _PFAmt1 = 0.00;
            Freightper = 0.00; FreightAmount = 0.00; FreightAmount1 = 0.00;


            double count = 0.0;
            double a = 0.0;

            double count1 = 0.0;
            double a1 = 0.0;

            double count2 = 0.0;
            double a2 = 0.0;

            double count3 = 0.0;
            double a3 = 0.0;

            double count4 = 0.0;
            double a4 = 0.0;

            String LState = "", VState = "";

            for (int i = 0; i < GrdRetDc.RowCount - 1; i++)
            {

                _Amount = Convert.ToDouble(GrdRetDc.Rows[i].Cells[13].Value);


                if (TxtLocCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                }
                if (TxtPartyCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "ViwAllVendorsNewGSTIn", "CustomerCode", TxtPartyCode.Text);
                }
                if (Convert.ToDouble(GrdRetDc.Rows[i].Cells[14].Value) > 0.00)
                {
                    if (LState == VState)
                    {

                        GST = Convert.ToDouble(GrdRetDc.Rows[i].Cells[14].Value) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST1 = Convert.ToDouble(GrdRetDc.Rows[i].Cells[14].Value);
                        GST = 0.00;
                    }
                }
                else
                {
                    GST = 0.00;
                }
                GrdRetDc.Rows[i].Cells[15].Value = GST;
                GrdRetDc.Rows[i].Cells[17].Value = GST;
                GrdRetDc.Rows[i].Cells[19].Value = GST1;
             
                GrdRetDc.Rows[i].Cells[16].Value = (((_Amount) * GST) / 100);
                GrdRetDc.Rows[i].Cells[18].Value = (((_Amount) * GST) / 100);
                GrdRetDc.Rows[i].Cells[20].Value = (((_Amount) * GST1) / 100);
                //GrdDespatch.Rows[i].Cells[32].Value = 0.00;
                CGST = CGST + ((_Amount) * GST) / 100;
                SGST = SGST + ((_Amount) * GST) / 100;
                IGST = IGST + ((_Amount) * GST1) / 100;
                UTGST = 0.00;
                _Tax = _Amount + Convert.ToDouble(GrdRetDc.Rows[i].Cells[16].Value) + Convert.ToDouble(GrdRetDc.Rows[i].Cells[18].Value) + Convert.ToDouble(GrdRetDc.Rows[i].Cells[20].Value);

            

                GrdRetDc.Rows[i].Cells[21].Value = _Tax;


              
                count = Convert.ToDouble(GrdRetDc.Rows[i].Cells[13].Value);
                a = a + count;

                textBox1.Text = Convert.ToString(a);


                count1 = Convert.ToDouble(GrdRetDc.Rows[i].Cells[16].Value);
                a1 = a1 + count1;

                textBox2.Text = Convert.ToString(a1);


                count2 = Convert.ToDouble(GrdRetDc.Rows[i].Cells[18].Value);
                a2 = a2 + count2;

                textBox3.Text = Convert.ToString(a2);


                count3 = Convert.ToDouble(GrdRetDc.Rows[i].Cells[20].Value);
                a3 = a3 + count3;

                textBox4.Text = Convert.ToString(a3);


                count4 = Convert.ToDouble(GrdRetDc.Rows[i].Cells[21].Value);
                a4 = a4 + count4;

                textBox5.Text = Convert.ToString(a4);

          
            }

        
        }

        private void LblDCNo_Click(object sender, EventArgs e)
        {

        }

        private void TxtDCNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccYear_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblS1_Click(object sender, EventArgs e)
        {

        }

        private void LblHelp_Click(object sender, EventArgs e)
        {

        }

        private void TxtVehicle_KeyPress(object sender, KeyPressEventArgs e)
        {
          
               

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtVehicle_DoubleClick_1(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("VehNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                FrmV.Show(this);
            }
        }

        private void TxtVehicle_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("VehNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVehicle_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            //DataTable dt = new DataTable();
            //dt = BL.DeleteRetDC(Convert.ToString(TxtVehicle.Text), "AutoCompleteVehicle");
            //if (dt.Rows.Count > 0)
            //{
            //    SW.SWSetAutoCompleteTextBox(TxtVehicle, dt);
            //}
        }

        public void AutoComplete()
        {
           
            DataTable dt = new DataTable();
            dt = BL.DeleteRetDC(Convert.ToString(TxtVehicle.Text), "AutoCompleteVehicle","");
            if (dt.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtVehicle, dt);
            }
            

        }

        private void GrdBatch_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
           
        }
        private void InnerDataDeleteF2(DataTable DT2, String PartCode, String Jobcard)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData2.Rows[j - 1]["PartCode"].ToString() == PartCode)) &&
                            (DtData2.Rows[j - 1]["DCNo"].ToString() == VntGrnNo & (DtData2.Rows[j - 1]["JobcardNo"].ToString() == Jobcard)))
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, Dcno;
                    Dcno = TxtJobDcNo.Text;
                    PartCode = TxtJobPartNo.Text;
                    JobCardNo = Convert.ToString(GrdBatch.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdBatch);
                    InnerDataDeleteF2(DtData2, PartCode,JobCardNo);
                }
                SW.SWRowHeaderNo(GrdBatch);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
               // int SelectedRow = GrdDc.Row;
                string DCNo = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        string PartCode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                        if ((DtData2.Rows[j - 1]["DCNo"].ToString() == DCNo & DtData2.Rows[j - 1]["PartCode"].ToString() == PartCode))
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
        private void InnerDataDel5(DataTable DT2)
        {
            try
            {
                
                string InvNo = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        string PartCode = Convert.ToString(GrdRetDc.CurrentRow.Cells[0].Value);
                        if (DtData3.Rows[j - 1]["FGItemCode"].ToString() == PartCode)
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

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            try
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
                //ChkInnerStockQty();
                TotalJobQty();
                double qty = Convert.ToDouble(GrdRetDc.CurrentRow.Cells[3].Value);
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
                        string com = Convert.ToString(TxtLocCode.Text + "" + TxtDCNo.Text + '/' + TxtAccYear.Text);
                        DRow2 = DtData2.NewRow();
                        DRow2["DCNo"] = Convert.ToString(com);
                        DRow2["PartCode"] = TxtJobPartNo.Text;
                        DRow2["JobCardNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[0].Value);
                        DRow2["Qty"] = Convert.ToString(GrdBatch.Rows[i].Cells[1].Value);
                        //DRow2["CSMNo"] = Convert.ToString(GrdBatch.Rows[i].Cells[2].Value);
                        DRow2["SINO"] = Convert.ToInt32(i + 1);
                        DRow2["Rowno"] = Convert.ToInt32(GrdRetDc.Rows.Count.ToString());

                        string JOBNo = Convert.ToString(GrdBatch.Rows[i].Cells[0].Value);
                        DataTable DT1 = new DataTable();
                        DT1 = BL.MGRNselectRetDC(JOBNo, TxtJobPartNo.Text, Convert.ToString(GrdBatch.Rows[i].Cells[1].Value), TxtLocCode.Text, Convert.ToString(com), "", TxtJobPartNo.Text, TxtMGrnno.Text);
                        //DT = BL.MGRNselectRetDC(JOBNo, TxtJobPartNo.Text, Convert.ToDouble(GrdBatch.Rows[i].Cells[1].Value), TxtLocCode.Text, Convert.ToString(com), "");
                        foreach (DataRow dr in DT1.Rows)
                        {
                            // if (/* some condition */)
                            DtData3.Rows.Add(dr.ItemArray);
                        }
                        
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
                    TxtCustDcNo.Text = SW.DuplicateFilter(CustDCNo).ToString();
                    TxtCustDcDt.Text = SW.DuplicateFilter(CustDCDate).ToString();

                    GrpJobCard.Visible = false;
            
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
             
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

        private void GrdMGrnno_Click(object sender, EventArgs e)
        {

        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                   
                    //DtData2.Rows.Clear();
                    GrdBatch.Rows.Clear();
                   
                    //DtData3.Rows.Clear();

                   // SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                   // CodeGen();
                    GrpJobCard.Visible = false;
                    GrpJobCard.SendToBack();
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMGrnno_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox5.Visible = true;
        }

        private void TxtMItemCode_MouseClick(object sender, MouseEventArgs e)
        {
            groupBox5.Visible = true;
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox5.Visible = false;
        }

        private void CmbBillType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbBillType.Text == "Billable")
            {
                TxtPoNo.Visible = true;
                label6.Visible = true;
                TxtPoNo.Clear();
                GrdRetDc.Rows.Clear();
               // CmbDesMode.Items.Clear();
                TxtRemarks.Clear();
            }
            else if (CmbBillType.Text == "Non Billable")
            {
                TxtPoNo.Visible = false;
                label6.Visible = false;
                TxtPoNo.Clear();
                GrdRetDc.Rows.Clear();
               // CmbDesMode.Items.Clear();
                TxtRemarks.Clear();
            }
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PONumber");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PONumber");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PONumber");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVehicle5_TextChanged(object sender, EventArgs e)
        {

        }

        private void txt1Code_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Itemcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txt1Code_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txt1Code_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txt1Code_TextChanged(object sender, EventArgs e)
        {

            try
            {
                //GrdOperation.Rows.Clear();
                if (txt1Code.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectRetDc(FrmView.listvar, "Get",txt1Code.Text);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNo(GrdOperation);
                        /*   for (int i = 0; i < row; i++)
                           {
                               GrdOperation.Rows.Add();
                               GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                               GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                               GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                               GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                           }*/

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

        private void txt1Code_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txt1Code, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void txtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void txtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void txtApprovedBy1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PrepareBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtApprovedBy1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PrepareBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtApprovedBy1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PrepareBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
               try
            {
                TxtCustDcDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


    }
}