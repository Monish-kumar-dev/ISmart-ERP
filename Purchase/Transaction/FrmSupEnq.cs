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


namespace SWOT_MFG
{
    public partial class FrmSupEnq : Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction;
        int _intIncNo;
        String ErrorResult;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0; 
        

        public FrmSupEnq()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            watermark();
        }

        //Form Load
        private void FrmSupEnq_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNocomp(GrdflxSupEnq);
            SW.SWRowHeaderNocomp(GrdSSuppEnq);
            GrdflxSupEnq.Rows.Count = 1;
            SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
          
           // FillGrid();
            TxtPageNo.Text = "1";
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            TxtLocationCode.Focus();

            GrdflxSupEnq.Cols[5].Editor = this.textBox1;
            GrdflxSupEnq.Cols[7].Editor = this.textBox2;
       
          
        }
                
        private void FillGrid()
        {
            GrdSSuppEnq.Rows.Count=1;
            DataTable DT = new DataTable();
            DT = BL.SelectSupEnq("FillGrid", "", "", "", MdlAuto.StrAccYear,"", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = DT.Rows[i]["EnquiryNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DT.Rows[i]["SupplierCode"].ToString(); ;
                    GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", GrdSSuppEnq[i + 1, 3].ToString());
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        private void FillGrid1()
        {
            GrdSSuppEnq.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectSupEnq("FillGrid1", "", "", "", MdlAuto.StrAccYear, "", "", "","");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = DT.Rows[i]["EnquiryNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = DT.Rows[i]["SupplierCode"].ToString(); ;
                    GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", GrdSSuppEnq[i + 1, 3].ToString());
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectSupEnq("FillGrid", "", "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FillData(DataTable dt)
        {
            GrdSSuppEnq.Rows.Count = 1;
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i + 1, 1] = dt.Rows[i]["EnquiryNo"].ToString();
                    GrdSSuppEnq[i + 1, 2] = Convert.ToDateTime(SW.SWGet_Name("EnqDate", "Tbl_SupEnqHd", "EnqNo", dt.Rows[i]["EnquiryNo"].ToString())).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i + 1, 3] = SW.SWGet_Name("SuppCode", "Tbl_SupEnqHd", "EnqNo", dt.Rows[i]["EnquiryNo"].ToString());
                    GrdSSuppEnq[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", GrdSSuppEnq[i + 1, 3].ToString());
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        //Form Key Press
        private void FrmSupEnq_KeyPress(object sender, KeyPressEventArgs e)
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

        //Change Record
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
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        //Code Generation for Enquiry No
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_SupEnqHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtEnqNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtPurIndNo.Focus();
                }
            }
        
        }

        private void CodeGenSupplier()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectSupEnq("SupplierCode", "","","","","","","","");
            if (dt.Rows.Count > 0)
            {
                int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtSupCode.Text = "VC" + Convert.ToString(String.Format("{0:D3}", incno + 1));
            }  
        }
        
        //Insert Table
        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEnqNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EnqNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EnqNo"] = Convert.ToString(com);
                DRow["SubGroupCode"] = Convert.ToString(GrdflxSupEnq[i+1,1]);
                DRow["ItemCode"] = Convert.ToString(GrdflxSupEnq[i+1,3]);
                DRow["Qty"] = Convert.ToString(GrdflxSupEnq[i+1, 5]);
                DRow["UOM"] = Convert.ToString(GrdflxSupEnq[i+1,6]);
                DRow["Remarks"] = Convert.ToString(GrdflxSupEnq[i+1,7]);
                DRow["MainGroupCode"] = Convert.ToString(GrdflxSupEnq[i+1, 8]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.SupEnqHdinsert(Type, com.ToString(), TxtEnqDate.Text,TxtEnqNo.Text,
            TxtAccYear.Text, TxtSupCode.Text,TxtSupName.Text,
            TxtDueDate.Text, TxtContPer.Text,TxtLocationCode.Text,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(),
            DtAllocate,TxtSupName.Text,TxtPurIndNo.Text,TxtPurIndDate.Text,TxtDeprtCode.Text,TxtDepName.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Enquiry No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                DtData.Rows.Clear();
                GrdflxSupEnq.Rows.Count = 1;
               
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                TxtLocationCode.Enabled = true;
                TxtLocationCode.BackColor = Color.White;
                TxtPurIndNo.Enabled = true;
                TxtPurIndNo.BackColor = Color.White;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //Delete Table
        private void DeleteTable(string Type)
        {
            string EnqNo = TxtLocationCode.Text + TxtEnqNo.Text + "/" + TxtAccYear.Text;
            BL.SelectSupEnq(Type, EnqNo, "", "", "","","","","");
        }

        //Call Search
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SupEnq":
                    SW.SWComSearch("PurchaseCallSearch", "SUPENQSUPENQ", "SupEnq", SWOT_MFG.MdlAuto.StrAccYear, TxtSSupCode.Text, txtLocCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                break;

                case "SupEnqLoc":
                SW.SWComSearch("PurchaseCallSearch", "SUPENQSLOCATION", "SupEnqLoc", SWOT_MFG.MdlAuto.StrAccYear, TxtSSupCode.Text, TxtSEnqNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;

                case "SupEnqSup":
                        SW.SWComSearch("PurchaseCallSearch", "SUPENQSSUPPLIER", "SupEnqSup", SWOT_MFG.MdlAuto.StrAccYear, txtLocCode.Text, TxtSEnqNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                    break;

                case "Supplier":
                    SW.SWComSearch("PurchaseCallSearch", "SUPENQSUPPLIER", "Supplier", "", "", "", "", "", "", "", "", "");
                    break;

                case "SupEnqGroup":
                    SW.SWComSearch("PurchaseCallSearch", "SUPENQSUPENQGROUP", "SupEnqGroup", "", "", "", "", "", "", "", "", "");
                    break;

                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "SUPENQLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                     break;

                case "PurInd":
                     SW.SWComSearch("PurchaseCallSearch", "SUPENQPURIND", "PurInd", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }
              
        //Show Records
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SupEnq":
                    TxtSEnqNo.Text = FrmViewNew.listvar;
                    break;
                case "SupEnqLoc":
                    txtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "SupEnqSup":
                      TxtSSupCode.Text = FrmViewNew.listvar;
                      TxtSSupName.Text = FrmViewNew.ListSubVar;
                    break;

                case "Supplier":
                    TxtSupCode.Text = FrmViewNew.listvar;
                    TxtSupName.Text = FrmViewNew.ListSubVar;
                    TxtContPer.Focus();
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtPurIndNo.Focus();
                    break;

                case "PurInd":
                    TxtPurIndNo.Text = FrmViewNew.listvar;
                    TxtPurIndDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtDeprtCode.Text = FrmViewNew.ListSubVar1;
                    TxtDepName.Text = FrmViewNew.ListSubVar2;
                    DataTable DT = BL.SelectSupEnq("FillMainGrid", FrmViewNew.listvar, "", "", "","","","","");
                    if (DT.Rows.Count > 0)
                    {
                           GrdflxSupEnq.Rows.Count = 1;
                        for (int i = 0; i <= DT.Rows.Count - 1; i++)
                        {
                            GrdflxSupEnq.Rows.Add();
                            GrdflxSupEnq[i + 1, 1] = DT.Rows[i]["SubGroupCode"].ToString();
                            GrdflxSupEnq[i + 1, 2] = DT.Rows[i]["SubGroupName"].ToString();
                            GrdflxSupEnq[i + 1, 3] = DT.Rows[i]["ItemCode"].ToString();
                            GrdflxSupEnq[i + 1, 4] = DT.Rows[i]["ItemName"].ToString();
                          GrdflxSupEnq[i + 1, 5] = DT.Rows[i]["Qty"].ToString();
                            GrdflxSupEnq[i + 1, 6] = DT.Rows[i]["UOM"].ToString();
                            GrdflxSupEnq[i + 1, 8] = DT.Rows[i]["MainGroupCode"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdflxSupEnq);
                        TxtSupCode.Focus();
                    }
                    break;
            }
        }
                 
        //Enquiry Date Key Press
        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
        //Cann't Change the Supplier Name
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSupName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmSupEnq_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit"); 
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
           
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GrdflxSupEnq))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);

                        }
                    }
                }
           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdflxSupEnq.Rows.Count = 1;
              
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                TxtLocationCode.Enabled = true;
                TxtLocationCode.BackColor = Color.White;
                TxtPurIndNo.Enabled = true;
                TxtPurIndNo.BackColor = Color.White;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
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

        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
                    
                e.Handled = true;
            }
        }

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
            }
        }
     
        private void TxtSupCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }
 
        private void TxtDueDate_Leave(object sender, EventArgs e)
        {
            if (TxtDueDate.Text != "")
            {
                if (TxtDueDate.TextLength < 10)
                {
                    SW.IsDate(TxtDueDate.Text);
                    TxtDueDate.Clear();
                    TxtDueDate.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtDueDate) == false)
                    {
                        if (SW.EntryDtChk("Due Date", Convert.ToDateTime(SW.SWDateNow().ToString("dd/MM/yyyy")), Convert.ToDateTime(TxtDueDate.Text), "Current Date") == false)
                        {
                            TxtDueDate.Text = "";
                            TxtDueDate.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");

                    }
                }
            }
        }

        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDueDate);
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
        }



        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                TxtDueDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }
        private void watermark()
        {
             TxtSEnqNo.ForeColor = Color.Gray;
            TxtSEnqNo.Text = "Press F1 For Choose";
            this.TxtSEnqNo.Leave += new System.EventHandler(this.TxtSEnqNo_Leave);
            this.TxtSEnqNo.Enter += new System.EventHandler(this.TxtSEnqNo_Enter);
            txtLocCode.ForeColor = Color.Gray;
            txtLocCode.Text = "Press F1 For Choose";
            this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
            this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
            TxtSSupName.ForeColor = Color.Gray;
            TxtSSupName.Text = "Press F1 For Choose";
            this.TxtSSupName.Leave += new System.EventHandler(this.TxtSSupName_Leave);
            this.TxtSSupName.Enter += new System.EventHandler(this.TxtSSupName_Enter);
        }

        private void TbCtrlSupEnq_SelectedIndexChanged(object sender, EventArgs e)
        {


            if (TbCtrlSupEnq.SelectedTab.Text == "Edit")
            {
                FillGrid1();
                if (GrdSSuppEnq.Rows.Count > 1)
                {

                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    watermark();
                    FillGrid();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));

                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                    FillGrid();
                }
                else
                {
                    FillGrid1();
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;


                }
            }
            else
            {

                
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void TxtSEnqNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupEnq");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
            FrmV.ShowDialog(this);
        }

        private void TxtSEnqNo_TextChanged(object sender, EventArgs e)
        {
           
        }

        public void DisplayDtTable(string EnqNo)
        {
            GrdflxSupEnq.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectSupEnq("SelectDt", EnqNo, "", "", "","","","","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdflxSupEnq.Rows.Add();
                    GrdflxSupEnq[i + 1, 1] = dt.Rows[i]["SubGroupCode"].ToString();
                    GrdflxSupEnq[i + 1, 2] = dt.Rows[i]["SubGroupName"].ToString();
                    GrdflxSupEnq[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    GrdflxSupEnq[i + 1, 4] = dt.Rows[i]["ItemName"].ToString();
                    GrdflxSupEnq[i + 1, 5] = dt.Rows[i]["Qty"].ToString();
                    GrdflxSupEnq[i + 1, 6] = dt.Rows[i]["UOM"].ToString();
                    GrdflxSupEnq[i + 1, 7] = dt.Rows[i]["Remarks"].ToString();
                    GrdflxSupEnq[i + 1, 8] = SW.SWGet_Name("MainGroup", "Tbl_itemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());

                }
                SW.SWRowHeaderNocomp(GrdflxSupEnq);
            }
        }

        public void DisplayHeaderTable(String EnqNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectSupEnq("SelectHd", EnqNo, "", "", "","","","","");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["EnquiryDate"]) == "")
                {
                    TxtEnqDate.Text = "";
                }
                else
                {
                    TxtEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }
                TxtContPer.Text = dt.Rows[0]["ConPerson"].ToString();
                TxtSupName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", TxtSupCode.Text);
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPurIndNo.Text = dt.Rows[0]["PurchaseIndentNo"].ToString();
                if (Convert.ToString(dt.Rows[0]["PurchaseIndentDate"]) == "")
                {
                    TxtPurIndDate.Text = "";
                }
                else
                {
                    TxtPurIndDate.Text = (Convert.ToDateTime(dt.Rows[0]["PurchaseIndentDate"]).ToString("dd/MM/yyyy"));
                }

                TxtDeprtCode.Text = dt.Rows[0]["DepartmentCode"].ToString();
                TxtDepName.Text = dt.Rows[0]["DepartmentName"].ToString();
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
            }
        }

        private void FrmSupEnq_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Supplier Enquiry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
           // Temp1 = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Supplier Enquiry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void TxtSEnqNo_Enter(object sender, EventArgs e)
        {
            if (TxtSEnqNo.Text == "Press F1 For Choose")
            {
                TxtSEnqNo.Text = "";
                TxtSEnqNo.ForeColor = Color.Black;
            }
        }

        private void TxtSEnqNo_Leave(object sender, EventArgs e)
        {
            if (TxtSEnqNo.Text.Length == 0)
            {
                TxtSEnqNo.Text = "Press F1 For Choose";
                TxtSEnqNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSEnqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupEnq");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSEnqNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SupEnq");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            watermark();
            TxtLocName.Clear();
            TxtSSupCode.Clear();
            FillGrid1();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }
       
        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp1.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp1.Visible = false;
                //CodeGen();
                DTP2.Value = DateTime.Now;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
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
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }
           
        private void TxtSupName_Leave(object sender, EventArgs e)
        {
            CodeGenSupplier();
        }

        private void TxtPurIndNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PurInd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtPurIndNo_Enter(object sender, EventArgs e)
        {
            LblHp2.Visible = true;
        }

        private void TxtPurIndNo_Leave(object sender, EventArgs e)
        {
            LblHp2.Visible = false;
        }

        private void TxtPurIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtPurIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PurInd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }
            
        private void SFill()
        
        {
            GrdSSuppEnq.Rows.Count=1;
            DataTable DT = new DataTable();
            int j = 0;
            DT = BL.SelectSupEnq("Get", TxtSEnqNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), MdlAuto.StrAccYear,txtLocCode.Text,"","",TxtSSupCode.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 1; i <= DT.Rows.Count; i++)
                {
                    GrdSSuppEnq.Rows.Add();
                    GrdSSuppEnq[i,1] = DT.Rows[i-1]["EnquiryNo"].ToString();
                    GrdSSuppEnq[i,2] = Convert.ToDateTime(DT.Rows[i-1]["EnquiryDate"]).ToString("dd/MM/yyyy");
                    GrdSSuppEnq[i,3] = DT.Rows[i-1]["SupplierCode"].ToString();
                    GrdSSuppEnq[i, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i - 1]["SupplierCode"].ToString());
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdSSuppEnq);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        

        
        
        private void GrdflxSupEnq_Leave(object sender, EventArgs e)
        {
          
        }

        private void GrdflxSupEnq_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void GrdflxSupEnq_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void GrdSSuppEnq_Click(object sender, EventArgs e)
        {

            if (GrdSSuppEnq.MouseRow > 0)
            {
                int selectedRow = GrdSSuppEnq.Row;
                if (GrdSSuppEnq.RowSel > 0)
                {
                    if (GrdSSuppEnq.ColSel == 5)
                    {
                        SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEnqNo.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                        TxtSupCode.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 3]);
                        TxtSupName.Text = Convert.ToString(GrdSSuppEnq[selectedRow, 4]);
                        DisplayHeaderTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdSSuppEnq[selectedRow, 1]));
                        SW.SWFormButtonStatus(this, "Update");
                        TbCtrlSupEnq.SelectedTab = Add;
                        TxtEnqNo.Enabled = false;
                        TxtEnqNo.BackColor = Color.LightGray;
                        TxtLocationCode.Enabled = false;
                        TxtLocationCode.BackColor = Color.LightGray;
                        TxtPurIndNo.Enabled = false;
                        TxtPurIndNo.BackColor = Color.LightGray;
                        GrdSSuppEnq.Col = 1;

                    }
                    else if (GrdSSuppEnq.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Purchase", "Supplier Enquiry");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Enquiry No", "Tbl_SupQuotHd", "EnquiryNo", Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "", "", "Supplier Quotation"))
                        {
                            GrdSSuppEnq.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(GrdSSuppEnq[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                if (GrdSSuppEnq.Rows.Count > 1)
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
                                TxtSEnqNo.Clear();
                                FillGrid();
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";

                                FillGrid();
                                GrdSSuppEnq.Col = 1;

                            }

                        }
                    }
                }
            }
        }

       
        private void TxtPageNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);

        }

        private void TxtPageNo_TextChanged_1(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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

        private void BtnPrevious_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click_1(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click_1(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_Validated_1(object sender, EventArgs e)
        {
                if (GrdSSuppEnq.Rows.Count > 1)
                {
                    if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                    {
                        SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    }
                }
           
        }

        private void button5_Click(object sender, EventArgs e)
        {
            if (GrdSSuppEnq.Rows.Count > 1)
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
            {
                TxtPageNo.Text = "1";
            }
            FillGrid();
            TxtPageNo_Validated_1("", e);
            watermark();
            TxtLocName.Clear();
            TxtSSupCode.Clear();
         
            txtLocCode.Focus();
        }

        private void TxtPurIndNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtContPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtContPer, e);
            SW.charValidate(TxtContPer, e);
        }

        private void TxtDueDate_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDueDate_Validating(object sender, CancelEventArgs e)
        {
            if (TxtDueDate.Text != "")
            {
                if (SW.EntryDtChk("Due Date", Convert.ToDateTime(SW.SWDateNow().ToString("dd/MM/yyyy")), Convert.ToDateTime(TxtDueDate.Text), "Current Date") == false)
                {
                    TxtDueDate.Text = "";
                    TxtDueDate.Focus();
                }
            }
        }

        private void TxtDueDate_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtDueDate.Text != "")
                {
                    DateTime StDate = Convert.ToDateTime(SW.SWDateNow().ToString("dd/MM/yyyy"));
                    DateTime ToDate = Convert.ToDateTime(TxtDueDate.Text);
                    if (StDate > ToDate)
                    {
                        MessageBox.Show("DueDate Should not Less than EnquiryDate", SW.strCompanyName);
                        TxtDueDate.Text = "";
                        TxtDueDate.Focus();
                    }
                }
            }
        }

   
        private void Emp()
        {
            if (txtLocCode.Text == "Press F1 For Choose")
            {
                txtLocCode.Text = "";
            }

            if (TxtSEnqNo.Text == "Press F1 For Choose")
            {
                TxtSEnqNo.Text = "";
            }
        }
        private void Emp1()
        {
            if (txtLocCode.Text == "")
            {
                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Choose";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);

            }
            if (TxtSEnqNo.Text == "")
            {
                TxtSEnqNo.ForeColor = Color.Gray;
                TxtSEnqNo.Text = "Press F1 For Choose";
                this.TxtSEnqNo.Leave += new System.EventHandler(this.TxtSEnqNo_Leave);
                this.TxtSEnqNo.Enter += new System.EventHandler(this.TxtSEnqNo_Enter);

            }
           
        }

        private void txtLocCode_Enter(object sender, EventArgs e)
        {
            if (txtLocCode.Text == "Press F1 For Choose")
            {
                txtLocCode.Text = "";
                txtLocCode.ForeColor = Color.Black;
            }
        }

        private void txtLocCode_Leave(object sender, EventArgs e)
        {
            if (txtLocCode.Text.Length == 0)
            {
                txtLocCode.Text = "Press F1 For Choose";
                txtLocCode.ForeColor = Color.LightGray;
            }
        }

        private void txtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupEnqLoc");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
            FrmV.ShowDialog(this);
        }

        private void txtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SupEnqLoc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupEnqLoc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSupName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SupEnqSup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupEnqSup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSupName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupEnqSup");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupEnquiry");
            FrmV.ShowDialog(this);
        }

        private void TxtSSupName_Leave(object sender, EventArgs e)
        {
            if (TxtSSupName.Text.Length == 0)
            {
                TxtSSupName.Text = "Press F1 For Choose";
                TxtSSupName.ForeColor = Color.LightGray;
            }
        }

        private void TxtSSupName_Enter(object sender, EventArgs e)
        {
            if (TxtSSupName.Text == "Press F1 For Choose")
            {
                TxtSSupName.Text = "";
                TxtSSupName.ForeColor = Color.Black;
            }
        }

        private void c1TextBox1_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void GrdSSuppEnq_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GrdflxSupEnq.Cols[5].Editor = this.textBox1;
            GrdflxSupEnq.Cols[7].Editor = this.textBox2;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
           
           SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }



        private void Stringcheck()
        {
            for (int i = 0; i < GrdflxSupEnq.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdflxSupEnq[i + 1, 5]) == "")
                              
                {
                    GrdflxSupEnq[i + 1, 5] = "0.00";
                }

            }
        }

        private void GrdflxSupEnq_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }
       
    }
}
