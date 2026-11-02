using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class FrmSupQuot : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();

        DataTable PageDt = new DataTable();
        DataTable DtData = new DataTable();
        String StrAction, ErrorResult;
        int _intIncNo;
        String UplodeFile = "";
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0; 


        public FrmSupQuot()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
           // SW.SWLabelColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid("Fill");
            
           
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

        //Form Load
        private void FrmSupQuot_Load(object sender, EventArgs e)
        {

            SW.SetFunctionalrights("Purchase", "Supplier Quotation");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            SW.SWRowHeaderNocomp(FlexGrdSupQuot);
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4))); 
            TxtLocationCode.Focus();
            filter();
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
          //  FillGrid("Fill");
            TxtPageNo.Text = "1";
            lhelp.Visible = false;
            LblHelp.Visible = false;
            lblS3.Visible = true;
            label1.Visible = true;
            FlexGrdSupQuot.Cols[7].Editor = this.textBox1;
            FlexGrdSupQuot.Cols[8].Editor = this.textBox2;
            FlexGrdSupQuot.Cols[11].Editor = this.textBox3;
            Digit();
            
        }
        

        //Form Key Press
        private void FrmSupQuot_KeyPress(object sender, KeyPressEventArgs e)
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

        //Change the Record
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
            
        }

        //Code Generation for Quotation No
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SupQuotHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtQuotNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        }

        //Insert data to Table
        private void InsertTable(string FlagType)
        {
            try
            {

                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DataTable DtInsert = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtData = new DataTable();


                String com = TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("QuotationNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
                DtData.Columns.Add(new DataColumn("DiscountPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(string)));

                for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["QuotationNo"] = Convert.ToString(com);
                    DRow["SubGroupCode"] = Convert.ToString(FlexGrdSupQuot[i + 1, 1]);
                    DRow["ItemCode"] = Convert.ToString(FlexGrdSupQuot[i + 1, 3]);
                    DRow["Qty"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 5]);
                    DRow["UOM"] = Convert.ToString(FlexGrdSupQuot[i + 1, 6]);
                    DRow["Rate"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
                    DRow["DiscountPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
                    DRow["DiscountAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 9]);
                    DRow["Amount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 10]);
                    DRow["Remarks"] = Convert.ToString(FlexGrdSupQuot[i + 1, 11]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DRow["MainGroupCode"] = Convert.ToString(FlexGrdSupQuot[i + 1, 12]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }
                if (txtfileupload.Text != "")
                {
                    FileCopy1();
                }
                DtInsert = BL.SupQuotHdinsert(com.ToString(), TxtAccYear.Text, TxtQuotDate.Text, TxtQuotNo.Text,
                    TxtEnqNo.Text, TxtSuppCode.Text, TxtSuppName.Text, TxtQuotRefNo.Text,
                    TxtQuotRefDate.Text, TxtKindAttn.Text, TxtPrice.Text, TxtPack.Text,
                    TxtSalesTax.Text, TxtForward.Text, TxtEd.Text, TxtDelivery.Text, TxtInsurance.Text,
                    TxtPayment.Text, TxtTotal.Text, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName,
                    SW.SWDateNow().ToString(),
                    FlagType, DtAllocate, UplodeFile, txtIndNo.Text);

                //Error Status
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Quotation No" + " "+ com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    FlexGrdSupQuot.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "Supplier Quotation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("Fill");
                    textreadonly(TxtLocationCode, TxtEnqNo, "add");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                    Digit();
                   
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                     }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Delete data from Table
        private void DeleteTable()
        {
            try
            {
                string QuotationNo = TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text;
                DataTable DT = BL.SelectSupQuot("Delete", QuotationNo,"","", "", "","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Call Search
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SupplierQuotation":
                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSUPPLIERQUOTATION", "SupplierQuotation", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;

                    case "SupEnquiry":
                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSUPENQUIRY", "SupEnquiry", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;

                    case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                    case "SQuatationNo":

                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSQUATATION", "SQuatationNo", MdlAuto.StrAccYear,TxtSLocationCode.Text,TxtSSupplierCode.Text ,TxtFrom.Text,  TxtTo.Text, "", "", "", "");
                        break;

                    case "SSupplier":

                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, TxtSLocationCode.Text, TxtSQuotNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSSupplierCode.Text, TxtSQuotNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;

                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void filter()
        {
            TxtSQuotNo.ForeColor = Color.Gray;
            TxtSQuotNo.Text = "Press F1 For Choose";
            this.TxtSQuotNo.Leave += new System.EventHandler(this.TxtSQuotNo_Leave);
            this.TxtSQuotNo.Enter += new System.EventHandler(this.TxtSQuotNo_Enter);
            TxtSLocationName.ForeColor = Color.Gray;
            TxtSLocationName.Text = "Press F1 For Choose";
            this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
            this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);
            TxtSSupplierName.ForeColor = Color.Gray;
            TxtSSupplierName.Text = "Press F1 For Choose";
            this.TxtSSupplierName.Leave += new System.EventHandler(this.TxtSSupplierName_Leave);
            this.TxtSSupplierName.Enter += new System.EventHandler(this.TxtSSupplierName_Enter);
        }

        //Show Records
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SQuatationNo":
                        TxtSQuotNo.Text = FrmViewNew.listvar;
                        TxtSQuotNo.ForeColor = Color.Black;
                     
                        break;

                    case "SupEnquiry":

                        TxtEnqNo.Text = FrmViewNew.listvar;
                        TxtEnqDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        TxtSuppCode.Text = FrmViewNew.ListSubVar1;
                        TxtSuppName.Text = FrmViewNew.ListSubVar2;
                        txtIndNo.Text = FrmViewNew.ListSubVar3;
                        DataTable DT = BL.SelectSupEnq("SelectDt", FrmViewNew.listvar, "", "","","","","","");
                        FlexGrdSupQuot.Rows.Count=1;
                        if(DT.Rows.Count > 0)
                        {
                          for(int i=0;i<DT.Rows.Count ; i++)
                            {
                                FlexGrdSupQuot.Rows.Add();
                                FlexGrdSupQuot[i+1, 1] = DT.Rows[i]["SubGroupCode"].ToString();
                                FlexGrdSupQuot[i+1, 2] = DT.Rows[i]["SubGroupName"].ToString();
                                FlexGrdSupQuot[i+1, 3] = DT.Rows[i]["ItemCode"].ToString();
                                FlexGrdSupQuot[i+1, 4]= DT.Rows[i]["ItemName"].ToString();
                                FlexGrdSupQuot[i+1, 5] = DT.Rows[i]["Qty"].ToString();
                                FlexGrdSupQuot[i+1, 6] = DT.Rows[i]["UOM"].ToString();
                                FlexGrdSupQuot[i + 1, 12] = SW.SWGet_Name("MainGroupCode", "Tbl_ItemSubGroup", "SubGroupCode", DT.Rows[i]["SubGroupCode"].ToString());
                            }
                          SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                        }
                        TxtQuotRefNo.Focus();
                        FlexGrdSupQuot.Col = 7;
                        break;


                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                        TxtEnqNo.Focus();
                        break;

                    case "SSupplier":
                        TxtSSupplierCode.Text = FrmViewNew.listvar;
                        TxtSSupplierName.Text = FrmViewNew.ListSubVar;
                        TxtSSupplierName.ForeColor = Color.Black;
                        break;

                    case "SLocation":
                        TxtSLocationCode.Text = FrmViewNew.listvar;
                        TxtSLocationName.Text = FrmViewNew.ListSubVar;
                        TxtSLocationName.ForeColor = Color.Black;
                        break;

                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Display Header values
        public void DisplayHeaderTable(String QuotationNo)
        {
            Digit();
            DataTable dt = new DataTable();
            dt = BL.SelectSupQuot("SelectHd", QuotationNo, "","","","", MdlAuto.StrAccYear,"","");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                {
                    TxtQuotDate.Text = "";
                }
                else
                {
                    TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                }
                TxtEnqNo.Text = dt.Rows[0]["EnquiryNo"].ToString();

                TxtEnqDate.Text = (Convert.ToDateTime(SW.SWGet_Name("EnqDate", "Tbl_SupEnqHd", "EnqNo", dt.Rows[0]["EnquiryNo"].ToString())).ToString("dd/MM/yyyy"));

                TxtSuppCode.Text = dt.Rows[0]["SupplierCode"].ToString();
                TxtSuppName.Text = dt.Rows[0]["SupplierName"].ToString();
                TxtQuotRefNo.Text = dt.Rows[0]["QuotationRefNo"].ToString();
                if (Convert.ToString(dt.Rows[0]["QuotationRefDate"]) == "")
                {
                    TxtQuotRefDate.Text = "";
                }
                else
                {
                    TxtQuotRefDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationRefDate"]).ToString("dd/MM/yyyy"));
                }
                TxtKindAttn.Text = dt.Rows[0]["KindAttn"].ToString();
                TxtPrice.Text = dt.Rows[0]["Price"].ToString();
                TxtPack.Text = dt.Rows[0]["Packing"].ToString();
                TxtSalesTax.Text = dt.Rows[0]["SalesTax"].ToString();
                TxtForward.Text = dt.Rows[0]["Forwarding"].ToString();
                TxtEd.Text = dt.Rows[0]["ED"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtPayment.Text = dt.Rows[0]["Payment"].ToString();
                TxtTotal.Text = dt.Rows[0]["Total"].ToString();
                txtfileupload.Text = dt.Rows[0]["UplodeFile"].ToString();
                txtIndNo.Text = dt.Rows[0]["PurchaseIndentNo"].ToString();
            }
            SW.SWRowHeaderNocomp(FlexGrdSupQuot);
        }
           
        public void DisplayDtTable(string QuotationNo)
        {
           
                DataTable dt = new DataTable();
                dt = BL.SelectSupQuot("SelectDt", QuotationNo,"","","","","","","");
                int row = dt.Rows.Count;
                FlexGrdSupQuot.Rows.Count=1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdSupQuot.Rows.Add();
                        FlexGrdSupQuot[i+1, 1]  = dt.Rows[i]["SubGroupCode"].ToString();
                        FlexGrdSupQuot[i+1, 2] = dt.Rows[i]["SubGroupName"].ToString();
                        FlexGrdSupQuot[i+1, 3] = dt.Rows[i]["ItemCode"].ToString();
                        FlexGrdSupQuot[i+1, 4]  = dt.Rows[i]["ItemName"].ToString();
                        FlexGrdSupQuot[i+1, 5]  = dt.Rows[i]["Qty"].ToString();
                        FlexGrdSupQuot[i+1, 6] = dt.Rows[i]["UOM"].ToString();
                        FlexGrdSupQuot[i+1, 7]  = dt.Rows[i]["Rate"].ToString();
                        FlexGrdSupQuot[i+1, 8]  = dt.Rows[i]["DiscountPer"].ToString();
                        FlexGrdSupQuot[i+1, 9] = dt.Rows[i]["DiscountAmount"].ToString();
                        FlexGrdSupQuot[i+1,10] = dt.Rows[i]["Amount"].ToString();
                        FlexGrdSupQuot[i+1, 11]  = dt.Rows[i]["Remarks"].ToString();
                        FlexGrdSupQuot[i + 1, 12] = dt.Rows[i]["MainGroupCode"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                }
           
        }

        //Quotation No KeyPress For Call F1 Search
        private void TxtQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation No Valiodated
        private void TxtQuotNo_Validated(object sender, EventArgs e)
        {
            if (TxtQuotNo.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("Tbl_SupQuotHd", "QuotationNo", TxtQuotNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtQuotNo.Text = "";
                        TxtQuotNo.Focus();
                    }
                }
            }
        }

        //Quotation Date Key Press
        private void TxtQuotDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

                    
        }

        ////Enquiry No Enter For F1 Lable Show
        private void TxtEnqNo_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                LblHelp.Visible = true;
            }
        }

        //Enquiry No KeyPress For Call F1 Search
        private void TxtEnqNo_KeyPress(object sender, KeyPressEventArgs e)
            {
        
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupEnquiry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        //Enquiry Date Leave For Date Lable Hide
        private void TxtEnqDate_Leave(object sender, EventArgs e)
        {

            if (TxtEnqDate.Text != "")
            {
                if (TxtQuotRefDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEnqDate.Text);
                    TxtEnqDate.Clear();
                    TxtEnqDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                    {
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
            }
        }
        

        //Enquiry Date Key Press
        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEnqDate);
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

        //Cann't change the supplier name 
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Cann't change the supplier code
        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation Ref Date Leave For Date Lable Hide
        private void TxtQuotRefDate_Leave(object sender, EventArgs e)
        {

                if (TxtQuotRefDate.Text != "")
                {

                    if (TxtQuotRefDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtQuotRefDate.Text);
                        TxtQuotRefDate.Clear();
                        TxtQuotRefDate.Focus();
                    }
                    else
                    {
                        if (SW.ValidateLeafYear(TxtQuotRefDate) == false)
                        {
                            if (SW.EntryDtChk("Quotation Referance Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtQuotRefDate.Text), "Quotation Date") == false)
                            {
                                TxtQuotRefDate.Clear();
                                TxtQuotRefDate.Focus();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid date");
                        }
                    }
                }
          
        }

        //Quotation Ref Date Key Press
        private void TxtQuotRefDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);

                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtQuotRefDate);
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
            else
            {
                MessageBox.Show("Select Location", SW.strCompanyName);
                TxtLocationCode.Focus();

            }
        }

     

        //calculate amount and total
        private void GrdSupQut_KeyUp(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    CalTotal();
            //}

            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        //Cnn't change the total textbox
        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtQuotRefNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtQuotRefNo, 2, 20, "QuotRefNo");

            if (StrAction == "Save")
            {
                if (TxtQuotRefNo.Text != "")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("QuotationRefNo", "Tbl_SupQuotHd", "SupplierCode", TxtSuppCode.Text, "AccYear", TxtAccYear.Text, "QuotationRefNo", TxtQuotRefNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Quotation Ref No Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtQuotRefNo.Clear();
                            TxtQuotRefNo.Focus();
                        }
                    }
                }
            }
        }

       

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }
        private void FrmSupQuot_FormClosing(object sender, FormClosingEventArgs e)
        {
           
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Supplier Quotation");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
           
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
           

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                   
                  
                }
                else
                {
                    StrAction = "Update";
                }
               
                     if ((SW.ValidateForm(this)) && (SW.SWFlxGridValidate(FlexGrdSupQuot)))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                   
                                    ChangeRecord(StrAction);
                                  
                                }
                            }
                        
      }




        private void TxtQuotDate_Leave(object sender, EventArgs e)
        {
            if (TxtQuotDate.Text != "")
            {
                if (TxtQuotDate.Text.Length < 10)
                {
                    SW.IsDate(TxtQuotDate.Text);
                    TxtQuotDate.Clear();
                    TxtQuotDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Quotation Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtQuotDate.Text), "Enquiry Date") == false)
                    {
                        TxtQuotDate.Text = "";
                        TxtQuotDate.Focus();
                    }
                }
            }
        }
          
        private void TxtEnqNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("SupEnquiry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.Show(this);
            }
        }

        private void TxtEnqNo_KeyDown(object sender, KeyEventArgs e)
        {
            
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SupEnquiry");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
           
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))

                {
                    SW.SetFunctionalrights("Purchase", "Supplier Quotation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdSupQuot.Rows.Count=1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtEnqNo.Focus();
                    textreadonly(TxtLocationCode, TxtEnqNo, "add");
                    Digit();
                  

                   }
           
        }

        private void TxtSQuotNo_DoubleClick(object sender, EventArgs e)
        {

               Callsearch("SQuatationNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.ShowDialog(this);
           
        }

        private void TxtSQuotNo_Enter(object sender, EventArgs e)
        {
            if (TxtSQuotNo.Text == "Press F1 For Choose")
            {
                TxtSQuotNo.Text = "";
                TxtSQuotNo.ForeColor = Color.Gray;

            }
            
        }

        private void TxtSQuotNo_Leave(object sender, EventArgs e)
        {
            if (TxtSQuotNo.Text.Length == 0)
            {
                TxtSQuotNo.Text = "Press F1 For Choose";
                TxtSQuotNo.ForeColor = Color.Gray;
            }
           
            
        }

        private void TxtSQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
              if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SQuatationNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
              e.Handled = true;
           
        }

        private void TxtSQuotNo_KeyDown(object sender, KeyEventArgs e)
        {
          
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SQuatationNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
           
        }

        private void TxtSQuotNo_TextChanged(object sender, EventArgs e)
        {
           
               //if (TxtSQuotNo.Text != "")
               // {
               //    FillGrid("Textchanged");
               //}
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            SFill("Show");
            TxtSQuotNo.Focus();
            TxtSQuotNo.Clear();
            TxtSLocationCode.Clear();
            TxtSSupplierCode.Clear();
            filter();
           
        }

      

      

     
        private void FrmSupQuot_Activated(object sender, EventArgs e)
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

        private void TblCtrlSuppQuot_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblCtrlSuppQuot.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlexGrdSuppQuotEnq.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    FillGrid("Fill");
                    filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid("Fill");
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("Fill");

                }

                else
                {

                    FillGrid("Fill");
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    Digit();
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                }
            }
            else
            {
               
                if (StrAction == "Cancel")
                { if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtLocationCode,TxtEnqNo, "add");
                     
                   }

                }
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                TxtQuotRefDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            else
            {
                MessageBox.Show("select the location", SW.strCompanyName);
                TxtQuotRefDate.Text = "";
                 TxtLocationCode.Focus();
            }

           
        }


        private void DTP2_Validated_1(object sender, EventArgs e)
        {
           
                if (TxtEnqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                    {
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
        }

        private void DTP3_Validated_1(object sender, EventArgs e)
        {
           if ((TxtQuotRefDate.Text != "") && (TxtLocationCode.Text!=""))
                {
                    if (SW.EntryDtChk("Quotation Referance Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtQuotRefDate.Text), "Quotation Date") == false)
                    {
                        TxtQuotRefDate.Clear();
                        TxtQuotRefDate.Focus();
                    }
                }
            
        }

        private void TxtEnqNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                    FrmV.ShowDialog(this);
                }
           
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
               
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lhelp.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lhelp.Visible = false;
             
            }
        }

     
           
        

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.CheckDateKeypress(TxtFrom, e);
             
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
          
        }
        
       
        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
          
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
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
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

      

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            
               
           
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
           
                if (TxtFrom.Text != "")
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            
        }

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            
        }

        private void BtnBrowse_Click(object sender, EventArgs e)

        {
                  
                     openFileDialog2.Filter = "PDF files|*.pdf";
                    DialogResult result = openFileDialog2.ShowDialog(); // Show the dialog.
                   
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog2.FileName;
                        String filename = DialogResult.ToString();
                        txtfileupload.Text = file;
                    }  
          
        }

        private void txtfileupload_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtfileupload_KeyPress(object sender, KeyPressEventArgs e)

        {
            e.Handled = true;
        }

      
     
     private void FileCopy1()
        {
            try
            {

                string sp = txtfileupload.Text;
                string[] sps;
                sps = sp.Split(".".ToCharArray());
                string fileName = "Quot" + TxtQuotNo.Text + Convert.ToString(TxtEnqNo.Text).ToString().Substring(0, 4) + Convert.ToString(TxtEnqNo.Text).ToString().Substring(6, 8) + ".pdf";
                string sourcePath = txtfileupload.Text;
                string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Quatation";

                string sourceFile = System.IO.Path.Combine(sourcePath);
                UplodeFile = System.IO.Path.Combine(sourcePath);
                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }
                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Quatation\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void FileDelete()
        {
               string sp =txtfileupload.Text;
                string[] sps;
                sps = sp.Split(".".ToCharArray());
                string fileName = "Quot" + TxtQuotNo.Text + Convert.ToString(TxtEnqNo.Text).ToString().Substring(0, 4) + Convert.ToString(TxtEnqNo.Text).ToString().Substring(6, 8) + ".pdf";
                 string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\Quatation\\" + fileName + "." + sps.Last();
                try
                {
                    System.IO.File.Delete(ExsitFile);
                }
                catch (System.IO.IOException e)
                {
                    Console.WriteLine(e.Message);
                    return;
                }
            
        }

        private void file()
        {
            try
            {

                System.Data.DataSet DtAllocate = new System.Data.DataSet();
                System.IO.FileInfo VarFile = new System.IO.FileInfo(txtfileupload.Text);
                string @StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\QuotDetail\\";
                string @StrFileName = "Quot" + TxtQuotNo.Text + Convert.ToString(TxtEnqNo.Text).ToString().Substring(0, 4) + Convert.ToString(TxtEnqNo.Text).ToString().Substring(6, 8) + ".pdf";
                string @StrFileName1 = @StrFolderPath + @StrFileName;
                
                System.IO.File.Copy(txtfileupload.Text, @StrFileName1, true);
                UplodeFile = StrFolderPath + StrFileName;
               MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);

            }
            catch (Exception E)
            {
                MessageBox.Show(E.Message);
            }
        }




        private void BtnPreview_Click(object sender, EventArgs e)
        {
           
                if (txtfileupload.Text != "")
                {
                    System.Diagnostics.Process.Start(txtfileupload.Text);
                }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
           TxtEnqNo.Focus();
              
            
        }

        private void TxtPrice_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                SW.SWNumeric(TxtPrice.Text, e);
           
        }

        private void TxtPack_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                SW.SWNumeric(TxtPack.Text, e);
            
        }

        private void TxtSalesTax_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                SW.SWNumeric(TxtSalesTax.Text, e);
           
        }

        private void TxtForward_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                SW.SWNumeric(TxtForward.Text, e);
            
        }

        private void TxtEd_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                SW.SWNumeric(TxtEd.Text, e);
          
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                SW.SWNumeric(TxtDelivery.Text, e);
           
        }

        private void TxtInsurance_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                SW.SWNumeric(TxtInsurance.Text, e);
           
        }

        private void TxtPayment_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.PageNoNumeric(TxtPayment, e);
            
        }

      
        #region Pagination

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlexGrdSuppQuotEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }

        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexGrdSuppQuotEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            PageDt = BL.SelectSupQuot("FillGrid1", "","","", "", "", MdlAuto.StrAccYear, "", "");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FillGrid(string Event)
        {

            FlexGrdSuppQuotEnq.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectSupQuot("FillGrid","","", "","","", MdlAuto.StrAccYear,CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
           

            FillData(dt);

        }


        private void FillData(DataTable Filldt)
        {
            FlexGrdSuppQuotEnq.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdSuppQuotEnq.Rows.Add();
                    FlexGrdSuppQuotEnq[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdSuppQuotEnq[i + 1, 1] = Filldt.Rows[i]["QuotationNo"].ToString();
                    FlexGrdSuppQuotEnq[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                    FlexGrdSuppQuotEnq[i + 1, 3] = Filldt.Rows[i]["EnquiryNo"].ToString();
                    FlexGrdSuppQuotEnq[i + 1, 4] = Filldt.Rows[i]["SupplierCode"].ToString();
                    FlexGrdSuppQuotEnq[i + 1, 5] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Filldt.Rows[i]["SupplierCode"].ToString());
                    FlexGrdSuppQuotEnq[i + 1, 6] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdSuppQuotEnq[i + 1, 7] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }



            }

        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdSuppQuotEnq.Rows.Count > 1)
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

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
              
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
           this.CurrentPageIndex = 1;
            TxtPageNo.Text=CurrentPageIndex.ToString();
            FillGrid("Fill");
              
        }

       

       #endregion

        private void FlexGrdSupQuot_Enter(object sender, EventArgs e)
        {
               
                if (FlexGrdSupQuot.ColSel == 7 || FlexGrdSupQuot.ColSel==8)
                {
                    CalTotal();
                }
        }

        private void FlexGrdSupQuot_Leave(object sender, EventArgs e)
        {
             
                
                CalTotal();
        }

        private void FlexGrdSupQuot_KeyDown(object sender, KeyEventArgs e)
        {
         
          
                
       }
         //calculate amount and total
        private void FlexGrdSupQuot_KeyUp(object sender, KeyEventArgs e)
        {
         CalTotal();
        }

        private void FlexGrdSuppQuotEnq_Click(object sender, EventArgs e)
        {
            
        }

        private void FlexGrdSupQuot_Click(object sender, EventArgs e)
        {

            CalTotal();
        }

        //*enabled false* //

        private void textreadonly(TextBox textvalue1, TextBox textvalue2, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;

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

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSQuotNo.Focus();
            TxtSQuotNo.Clear();
            TxtSLocationCode.Clear();
            TxtSSupplierCode.Clear();
            filter();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPageNo.Text,e);
        }

        private void FlexGrdSupQuot_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void FlexGrdSupQuot_LeaveCell(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtSLocationName_Enter(object sender, EventArgs e)
        {
            if (TxtSLocationName.Text == "Press F1 For Choose")
            {
                TxtSLocationName.Text = "";
                TxtSLocationName.ForeColor = Color.Gray;

            }
        }

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            if (TxtSLocationName.Text.Length == 0)
            {
                TxtSLocationName.Text = "Press F1 For Choose";
                TxtSLocationName.ForeColor = Color.Gray;
            }
        }

        private void TxtSSupplierName_Enter(object sender, EventArgs e)
        {
            if (TxtSSupplierName.Text == "Press F1 For Choose")
            {
                TxtSSupplierName.Text = "";
                TxtSSupplierName.ForeColor = Color.Gray;

            }
        }

        private void TxtSSupplierName_Leave(object sender, EventArgs e)
        {
            if (TxtSSupplierName.Text.Length == 0)
            {
                TxtSSupplierName.Text = "Press F1 For Choose";
                TxtSSupplierName.ForeColor = Color.Gray;
            }
        }


        private void Emt()
        {
            if (TxtSQuotNo.Text == "Press F1 For Choose")
            {
                TxtSQuotNo.Text = "";
            }
            if (TxtSSupplierName.Text == "Press F1 For Choose")
            {
                TxtSSupplierName.Text = "";
            }
            if (TxtSLocationName.Text == "Press F1 For Choose")
            {
                TxtSLocationName.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSQuotNo.Text == "")
            {
                TxtSQuotNo.ForeColor = Color.Gray;
                TxtSQuotNo.Text = "Press F1 For Choose";
                this.TxtSQuotNo.Leave += new System.EventHandler(this.TxtSQuotNo_Leave);
                this.TxtSQuotNo.Enter += new System.EventHandler(this.TxtSQuotNo_Enter);
            }
            if (TxtSSupplierName.Text == "")
            {
                TxtSSupplierName.ForeColor = Color.Gray;
                TxtSSupplierName.Text = "Press F1 For Choose";
                this.TxtSSupplierName.Leave += new System.EventHandler(this.TxtSSupplierName_Leave);
                this.TxtSSupplierName.Enter += new System.EventHandler(this.TxtSSupplierName_Enter);

            }
            if (TxtSLocationName.Text == "")
            {
                TxtSLocationName.ForeColor = Color.Gray;
                TxtSLocationName.Text = "Press F1 For Choose";
                this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
                this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);

            }


        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
            FrmV.ShowDialog(this);
        }

        private void TxtSSupplierName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SSupplier");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
            FrmV.ShowDialog(this);
        }

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupplierQuotation");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emt();
            SFill("Process");
            sShow();
        }
        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            FlexGrdSuppQuotEnq.Rows.Count = 1;
            if (Event == "Process")
            {
                Filldt = BL.SelectSupQuot("Process", TxtSQuotNo.Text,TxtSSupplierCode.Text,TxtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "","");
            }
            else
            {
                Filldt = BL.SelectSupQuot("FillGrid1", "", "", "","", "",MdlAuto.StrAccYear, "", "");
            }
         
              if (Filldt.Rows.Count > 0)
                        {
                            for (int i = 0; i < Filldt.Rows.Count; i++)
                            {
                                FlexGrdSuppQuotEnq.Rows.Add();
                                FlexGrdSuppQuotEnq[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 1] = Filldt.Rows[i]["QuotationNo"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                                FlexGrdSuppQuotEnq[i + 1, 3] = Filldt.Rows[i]["EnquiryNo"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 4] = Filldt.Rows[i]["SupplierCode"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 5] = Filldt.Rows[i]["SupplierName"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 6] = Filldt.Rows[i]["LocationCode"].ToString();
                                FlexGrdSuppQuotEnq[i + 1, 7] = Filldt.Rows[i]["LocationName"].ToString();
                            }
                        }
                    }

        private void FlexGrdSuppQuotEnq_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdSuppQuotEnq.MouseRow > 0)
                {
                    int selectedRow = FlexGrdSuppQuotEnq.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]) != "")
                        {
                            if (FlexGrdSuppQuotEnq.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Purchase", "Supplier Quotation");

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtLocationCode.Text = Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 6]);
                                TxtLocationName.Text = Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 7]);
                                string sp = (Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                TblCtrlSuppQuot.SelectedTab = Add;
                                TxtQuotNo.Focus();
                                textreadonly(TxtLocationCode, TxtEnqNo, "update");
                                CalTotal();
                                FlexGrdSuppQuotEnq.Col = 1;
                                Digit();
                            }
                            else if (FlexGrdSuppQuotEnq.ColSel == 9)
                            {
                                SW.SetFunctionalrights("Purchase", "Supplier Quotation");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allowed", CompanyName);
                                    return;
                                }
                                FlexGrdSuppQuotEnq.Col = 1;
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {

                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    string sp = (Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]));
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                                    TxtAccYear.Text = sps[1];
                                    DisplayHeaderTable(Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]));

                                    DeleteDtData = BL.SelectSupQuot("Delete", Convert.ToString(FlexGrdSuppQuotEnq[selectedRow, 1]), "", "", "", "", MdlAuto.StrUserName, "", "");
                                    if (txtfileupload.Text != "")
                                    {
                                        FileDelete();
                                    }
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    DtData.Rows.Clear();
                                    FlexGrdSupQuot.Rows.Count = 1;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid("Fill");
                                    textreadonly(TxtLocationCode, TxtEnqNo, "add");
                                    if (FlexGrdSuppQuotEnq.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;

                                    }

                                    SW.SWCntrlsClear(this);
                                    TxtSQuotNo.Clear();
                                    FillGrid("Fill");
                                    FlexGrdSupQuot.Rows.Count = 1;
                                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                    filter();
                                    Digit();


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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox2, e);
        }

        private void FlexGrdSupQuot_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGrdSupQuot.Cols[7].Editor = this.textBox1;
            FlexGrdSupQuot.Cols[8].Editor = this.textBox2;
            FlexGrdSupQuot.Cols[11].Editor = this.textBox3;
        }

        private void TxtQuotRefDate_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtPrice_Enter(object sender, EventArgs e)
        {
            TxtPrice.SelectAll();
        }

        private void TxtPack_Enter(object sender, EventArgs e)
        {
            TxtPack.SelectAll();
        }

        private void TxtSalesTax_Enter(object sender, EventArgs e)
        {
            TxtSalesTax.SelectAll();
        }

        private void TxtForward_Enter(object sender, EventArgs e)
        {
            TxtForward.SelectAll();
        }

        private void TxtEd_Enter(object sender, EventArgs e)
        {
            TxtEd.SelectAll();
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            TxtDelivery.SelectAll();
        }

        private void TxtInsurance_Enter(object sender, EventArgs e)
        {
            TxtInsurance.SelectAll();
        }

        private void TxtPayment_Enter(object sender, EventArgs e)
        {
            TxtPayment.SelectAll();
        }



        //calculate amount and total
        private void CalTotal()
       {

            try
            {
                Digit();
                Stringcheck();
                Double _Qty, _Rate, _Amount, _GridAmount, _DiscountPer, _DiscountAmt, _TotalAmt, TxtAmount, Amt;
                _TotalAmt = 0;
                

                for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdSupQuot[i + 1, 8])))
                    {
                        if (Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]) <= 100)
                        {


                            _Qty = Convert.ToDouble(FlexGrdSupQuot[i + 1, 5]);
                            _Rate = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
                            _DiscountPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
                            _Amount = Convert.ToDouble(_Qty * _Rate);
                            FlexGrdSupQuot[i + 1, 10] = Convert.ToDouble(_Amount);
                            _DiscountAmt = (_Amount * _DiscountPer / 100);
                            FlexGrdSupQuot[i + 1, 9] = _DiscountAmt.ToString();
                            FlexGrdSupQuot[i + 1, 10] = Convert.ToDouble(_Amount);
                            _GridAmount = Convert.ToDouble(FlexGrdSupQuot[i + 1, 10]);
                            _GridAmount = _GridAmount - _DiscountAmt;
                            FlexGrdSupQuot[i + 1, 10] = _GridAmount; 

                              TxtAmount = (Convert.ToDouble(TxtPrice.Text)) + (Convert.ToDouble(TxtPack.Text)) + (Convert.ToDouble(TxtSalesTax.Text)) + (Convert.ToDouble(TxtForward.Text)) + (Convert.ToDouble(TxtEd.Text)) +
                                (Convert.ToDouble(TxtDelivery.Text)) + (Convert.ToDouble(TxtInsurance.Text)) + (Convert.ToDouble(TxtPayment.Text));
                              _TotalAmt = _TotalAmt + _GridAmount + TxtAmount;
                            TxtTotal.Text = _TotalAmt.ToString();
                        }
                        else
                        {
                            MessageBox.Show("Percentage should not be greater than 100");
                            FlexGrdSupQuot.Col = 8;
                            FlexGrdSupQuot[i + 1, 8] = "0.00";

                        }
                    }
                    else
                    {
                        FlexGrdSupQuot[i + 1, 8] = "";
                        FlexGrdSupQuot[i + 1, 9] = "";
                        _Qty = Convert.ToDouble(FlexGrdSupQuot[i + 1, 5]);
                        if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdSupQuot[i + 1, 7])))
                        {
                            _Rate = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
                        }
                        else
                        {
                            _Rate = 0.00;
                        }
                        _Amount = Convert.ToDouble(_Qty * _Rate);
                        FlexGrdSupQuot[i + 1, 10] = Convert.ToDouble(_Amount);
                        Amt = Convert.ToDouble(FlexGrdSupQuot[i + 1, 10]);
                        TxtAmount = (Convert.ToDouble(TxtPrice.Text)) + (Convert.ToDouble(TxtPack.Text)) + (Convert.ToDouble(TxtSalesTax.Text)) + (Convert.ToDouble(TxtForward.Text)) + (Convert.ToDouble(TxtEd.Text)) +
                                (Convert.ToDouble(TxtDelivery.Text)) + (Convert.ToDouble(TxtInsurance.Text)) + (Convert.ToDouble(TxtPayment.Text));
                       Double tAmt= Amt + (TxtAmount);
                       TxtTotal.Text = tAmt.ToString();
                    }
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 7]) == "")
                {
                    FlexGrdSupQuot[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 8]) == "")
                {
                    FlexGrdSupQuot[i + 1, 8] = "0.00";
                }

            }
        }
        private void FlexGrdSupQuot_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

            Stringcheck();
        }

        private void Digit()
        {
            if (TxtPrice.Text == "") TxtPrice.Text = "0.00";
            if (TxtPack.Text == "") TxtPack.Text = "0.00";
            if (TxtSalesTax.Text == "") TxtSalesTax.Text = "0.00";
            if (TxtForward.Text == "") TxtForward.Text = "0.00";
            if (TxtEd.Text == "") TxtEd.Text = "0.00";
            if (TxtDelivery.Text == "") TxtDelivery.Text = "0.00";
            if (TxtInsurance.Text == "") TxtInsurance.Text = "0.00";
            if (TxtPayment.Text == "") TxtPayment.Text = "0.00";
           
        }

        private void TxtPrice_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtSalesTax_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtPack_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtForward_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtEd_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtDelivery_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtInsurance_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void TxtPayment_TextChanged(object sender, EventArgs e)
        {
            CalTotal();
        }

  }
}
     
 
      
       
     

       

     
      

       
  

        
       
   