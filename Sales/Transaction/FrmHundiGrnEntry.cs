using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;
using System.Diagnostics;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;


namespace SWOT_MFG
{
    public partial class FrmHundiGrnEntry : Form
    {
         SWOTCommonNew SW = new SWOTCommonNew();
          Blayer BL = new Blayer();
        BarcodeGenerator BG = new BarcodeGenerator();
         int _intIncNo, Incno;
         string FileExtension = "";
         String StrAction, ErrorResult, TmpInc;
         DataTable DtData2 = new DataTable();
         DataTable DtData1 = new DataTable();
         String UplodeFile = "";   
        public FrmHundiGrnEntry()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void FrmHundiGrnEntry_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdHun);
            SW.SWRowHeaderNocomp(GrdSHun);
            SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");          
            FillGrid();
            CodeGen();
            DtpSI.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

        }
        private void FillGrid()
        {
            try
            {
                //GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectHundiGrn("", "Fill");
                if (dt.Rows.Count > 0)
                {
                    //GrdSHun.DataSource = null;
                    GrdSHun.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdSHun);
                }
                else
                {
                    GrdSHun.DataSource = dt;
                    GrdSHun.Refresh();
                    //GrdSHun.Rows.Add();
                }
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdSHun.Rows.Add();
                    //    GrdSHun[i + 1, 1] = dt.Rows[i]["Sino"].ToString();
                    //    GrdSHun[i + 1, 2] = dt.Rows[i]["SinoDate"].ToString();
                    //    GrdSHun[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                    //    GrdSHun[i + 1, 4] = dt.Rows[i]["CustomerName"].ToString();

                    //}
                
                 
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectHundiGrn("", "ShowAll");
                if (dt.Rows.Count > 0)
                {
                    GrdSHun.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdSHun);
                }
                else
                {
                    GrdSHun.DataSource = dt;
                    GrdSHun.Refresh();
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
                    case "HGRNCUST1":
                        SW.SWComSearch("USPS_HundiGrnCallsearch", "HGRNCUST1", "HGRNCUST1", "", "", "", "", "", "", "", "", "");
                        break;
                    case "HGRNCUST":
                        SW.SWComSearch("USPS_HundiGrnCallsearch", "HGRNCUST", "HGRNCUST","","", "", "", "", "", "", "", "");                     
                        break;
                    case "Location":
                        SW.SWComSearch("USPS_HundiGrnCallsearch", "Location", "Location","","", "", "", "", "", "", "", "");
                        break;
                    case "INVOICE":
                        SW.SWComSearch("USPS_HundiGrnCallsearch", "INVOICE", "INVOICE", "", "", "", "", "", "", "", "", "");                        
                        break;

                    case "SINOHUN":
                        SW.SWComSearch("USPS_HundiGrnCallsearch", "SINOHUN", "SINOHUN", "", "", "", "", "", "", "", "", "");                     
                        break;
                }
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

                    case "HGRNCUST1":
                        Txtcustcode1.Text = FrmViewNew.listvar;
                        TxtCustName1.Text = FrmViewNew.ListSubVar;
                        break;
                    case "HGRNCUST":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;                  
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "INVOICE":
                        int CurRow = GrdHun.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdHun, FrmViewNew.listvar, 1))
                        {
                            // GrdflxSuppPrice.Rows.Add();
                            GrdHun[CurRow, 1] = FrmViewNew.listvar;
                            GrdHun[CurRow, 2] = FrmViewNew.ListSubVar;
                            GrdHun[CurRow, 3] = FrmViewNew.ListSubVar1;
                            GrdHun[CurRow, 4] = FrmViewNew.ListSubVar2;                           
                            GrdHun[CurRow, 7] = FrmViewNew.ListSubVar3;
                            GrdHun[CurRow, 11] = FrmViewNew.ListSubVar4;
                            GrdHun[CurRow, 12] = FrmViewNew.ListSubVar5;                          
                            
                        }                     
                        SW.SWRowHeaderNocomp(GrdHun);
                        break;
                    case "SINOHUN":
                        TxtSSIno.Text = FrmViewNew.listvar;                   
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        protected void CodeGen()
        {
            int _intIncNo = SW.SWGetMaxCode("Tbl_HundiHt", "IncNo", "", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtHunSINo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
            DtpSI.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAcccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocCode.Text + TxtHunSINo.Text + "/" + TxtAcccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sino", typeof(String)));
            DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("InvoiceDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("DcQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("GrnNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("GrnDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RectQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AcctQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("RejQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("StoreDate", typeof(String)));
            for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GrdHun[i + 1, 8]) > 0)
                {

                    DRow = DtData.NewRow();
                    DRow["Sino"] = Convert.ToString(com);
                    DRow["InvoiceNo"] = Convert.ToString(GrdHun[i + 1, 1]);
                    DRow["InvoiceDate"] = Convert.ToString(GrdHun[i + 1, 2]);
                    DRow["PartCode"] = Convert.ToString(GrdHun[i + 1, 3]);
                    DRow["PartName"] = Convert.ToString(GrdHun[i + 1, 4]);
                    DRow["GrnNo"] = Convert.ToString(GrdHun[i + 1, 5]);
                    DRow["GrnDate"] = Convert.ToString(GrdHun[i + 1, 6]);
                    DRow["DcQty"] = Convert.ToDouble(GrdHun[i + 1, 7]);
                    DRow["RectQty"] = Convert.ToDouble(GrdHun[i + 1, 8]);
                    DRow["AcctQty"] = Convert.ToDouble(GrdHun[i + 1, 9]);
                    DRow["RejQty"] = Convert.ToDouble(GrdHun[i + 1, 10]);
                    DRow["Uom"] = Convert.ToString(GrdHun[i + 1, 11]);
                    DRow["Amount"] = Convert.ToDouble(GrdHun[i + 1, 12]);
                    DRow["Remarks"] = Convert.ToString(GrdHun[i + 1, 13]);
                    //DRow["StoreDate"] = Convert.ToString(GrdHun[i + 1, 14]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
         
            DtInsert = BL.HunciGrn(com.ToString(), DtpSI.Text, TxtHunSINo.Text, DtAllocate, TxtFrom.Text, TxtTo.Text, TxtCustCode.Text,
                TxtCustName.Text, SWOT_MFG.MdlAuto.StrAccYear, Type, TxtLocCode.Text, txtfileuploadDt.Text);          
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);           
                SW.SWFormButtonStatus(this, StrAction);

                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
                GrdHun.Rows.Count = 1;
                GrdHun.Rows.Count = 2;
                CodeGen();
                          }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
            }

       
        private void InsertTable1(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocCode.Text + TxtHunSINo.Text + "/" + TxtAcccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sino", typeof(String)));
            DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("InvoiceDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("DcQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("ASNNO", typeof(String)));
            DtData.Columns.Add(new DataColumn("GrnDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("REQNO", typeof(String)));
            DtData.Columns.Add(new DataColumn("AcctQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("RejQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("StoreDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("BarCode", typeof(Image)));
            for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
            {
                 

                    DRow = DtData.NewRow();
                    DRow["Sino"] = Convert.ToString(com);
                    DRow["InvoiceNo"] = Convert.ToString(c1FlexGrid1[i + 1, 1]);
                    DRow["InvoiceDate"] = Convert.ToString(c1FlexGrid1[i + 1, 2]);
                    DRow["PartCode"] = Convert.ToString(c1FlexGrid1[i + 1, 3]);
                    DRow["PartName"] = Convert.ToString(c1FlexGrid1[i + 1, 4]);
                    DRow["ASNNO"] = Convert.ToString(c1FlexGrid1[i + 1, 5]);
                    DRow["GrnDate"] = Convert.ToString(c1FlexGrid1[i + 1, 6]);
                    DRow["DcQty"] = Convert.ToDouble(c1FlexGrid1[i + 1, 7]);
                    DRow["REQNO"] = Convert.ToString(c1FlexGrid1[i + 1, 8]);
                    DRow["AcctQty"] = Convert.ToDouble(c1FlexGrid1[i + 1, 9]);
                    DRow["RejQty"] = Convert.ToDouble(c1FlexGrid1[i + 1, 10]);
                    DRow["Uom"] = Convert.ToString(c1FlexGrid1[i + 1, 11]);
                    DRow["Amount"] = Convert.ToDouble(c1FlexGrid1[i + 1, 12]);
                    DRow["Remarks"] = Convert.ToString(c1FlexGrid1[i + 1, 13]);
                   // DRow["BarCode"] = BG.Encode(Convert.ToString(c1FlexGrid1[i + 1, 5]), picEncodedBarCode.Height + 100, picEncodedBarCode.Width + 250, "BARCODE128", picEncodedBarCode);
                    
                    //DRow["StoreDate"] = Convert.ToString(GrdHun[i + 1, 14]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                
            }

            DtInsert = BL.HunciGrn1(com.ToString(), DtpSI.Text, TxtHunSINo.Text, DtAllocate, TxtFrom.Text, TxtTo.Text, TxtCustCode.Text,
                TxtCustName.Text, SWOT_MFG.MdlAuto.StrAccYear, Type, TxtLocCode.Text, txtfileuploadDt.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";               
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 2;
               
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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
            if (TxtFrom.Text == "")
            {
                MessageBox.Show("From date Should not be empty", SW.strCompanyName);
                return;
            }
            if (TxtTo.Text == "")
            {
                MessageBox.Show("To date Should not be empty", SW.strCompanyName);
                return;
            }
           // int h = 0;

            if (SW.ValidateForm(this))
            {
            if (GrdHun.Rows.Count > 1)
            {
                for (int g = 0; g < GrdHun.Rows.Count - 1; g++)
                {
                    if (GrdHun[g + 1, 5] == "" || GrdHun[g + 1, 5] == null)
                    {
                        GrdHun.Rows.Remove(g + 1);
                        g--;
                    }
                }
            }
            if (GrdHun.Rows.Count == 1)
            {
                MessageBox.Show("Please Process",SW.strCompanyName);
                return;
            }
            //ChkQty();
          
                if (SW.SWFlxGridValidate(GrdHun))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
                return;
            }
        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";            
                SW.SWFormButtonStatus(this, StrAction);            
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                GrdHun.Rows.Count = 1;
                GrdHun.Rows.Count = 2;
                StrAction = "Save";              
                FillGrid();
                CodeGen();
                TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
              
            }

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            FrmV.Show(this);
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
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

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void GrdHun_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdHun.RowSel >= 1)
            //{
            //    if (GrdHun.MouseRow > 0)
            //    {
            //        if (GrdHun.ColSel == 1)
            //        {
            //            Callsearch("INVOICE");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            //            FrmV.Show(this);
            //        }
            //    }
            //}
        }

        private void GrdHun_Enter(object sender, EventArgs e)
        {
        //    LblHelp1.Visible = true;
        //    LblDelRow.Visible = true;
        //    LblInsRow.Visible = true;

        }

        private void GrdHun_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdHun.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdHun, GrdHun.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdHun);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdHun);
            }
            //if ((int)e.KeyCode == keyCode)
            //{
            //    if (GrdHun.ColSel == 1)
            //    {
            //        //if (ChkOpenPo.Checked == false)
            //        {
            //            Callsearch("INVOICE");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            //            FrmV.Show(this);
            //        }
            //    }
            //}
        }

        private void GrdHun_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int selectedRows = GrdHun.Row;
            //if (GrdHun.ColSel == 1)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {

            //        Callsearch("INVOICE");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            //        FrmV.Show(this);
            //    }
            //}
        }

        private void TxtSSIno_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SINOHUN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            FrmV.Show(this);
        }

        private void TxtSSIno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSIno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("SINOHUN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
        }

        private void TxtSSIno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("SINOHUN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtSSIno_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            FillGrid1();
            TxtSSIno.Focus();
            TxtSSIno.Clear();
        }
     public void DisplayDt(String Sino)
        {
            
            DataTable DT = new DataTable();
            GrdHun.Rows.Count = 1;
            DT = BL.SelectHundiGrn(Sino,"SelectDt");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                //GrdHun.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {
                    GrdHun.Rows.Add();
                    GrdHun[i + 1, 1] = DT.Rows[i]["InvoiceNo"].ToString();
                    GrdHun[i + 1, 2] = DT.Rows[i]["InvoiceDate"].ToString();
                    GrdHun[i + 1, 3] = DT.Rows[i]["PartCode"].ToString();
                    GrdHun[i + 1, 4] = DT.Rows[i]["PartName"].ToString();
                    GrdHun[i + 1, 5] = DT.Rows[i]["GrnNo"].ToString();
                    GrdHun[i + 1, 6] = DT.Rows[i]["GrnDate"].ToString();
                    GrdHun[i + 1, 7] = DT.Rows[i]["DcQty"].ToString();

                     GrdHun[i + 1, 8] = DT.Rows[i]["RectQty"].ToString();
                     GrdHun[i + 1, 9] = DT.Rows[i]["AcctQty"].ToString();
                     GrdHun[i + 1, 10] = DT.Rows[i]["RejQty"].ToString();
                     GrdHun[i + 1, 11] = DT.Rows[i]["Uom"].ToString();
                     GrdHun[i + 1, 12] = DT.Rows[i]["Amount"].ToString();
                     GrdHun[i + 1, 13] = DT.Rows[i]["Remarks"].ToString();
                              
               
            }
            SW.SWRowHeaderNocomp(GrdHun);
        }
     }
          public void Displayht(String Sino)
        {
            DataTable DT = BL.SelectHundiGrn(Sino,"Select");
            if (DT.Rows.Count > 0)
            {
                string sp = Sino;
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtHunSINo.Text = sps[0].Substring(Convert.ToInt32(DT.Rows[0]["LocationCode"].ToString().Length));
               // TxtHunSINo.Text = DT.Rows[0]["Sino"].ToString();
                TxtAcccyr.Text = DT.Rows[0]["Accyr"].ToString();
                DtpSI.Text = Convert.ToDateTime(DT.Rows[0]["SinoDate"]).ToString("dd/MM/yyyy");
                TxtFrom.Text = Convert.ToDateTime(DT.Rows[0]["CuttOffDateFrom"]).ToString("dd/MM/yyyy");
                TxtLocCode.Text = DT.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                TxtTo.Text = Convert.ToDateTime(DT.Rows[0]["CutOffDateTo"]).ToString("dd/MM/yyyy");
                TxtCustCode.Text = DT.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DT.Rows[0]["CustomerName"].ToString();
                txtfileuploadDt.Text = DT.Rows[0]["Filepath"].ToString();   
            }

        }

        private void GrdSHun_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdSHun.MouseRow > 0)
            {

                int selectedRow = GrdSHun.Row;

                if (GrdSHun.ColSel == 7)
                {
                    SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    Displayht(Convert.ToString(GrdSHun[selectedRow, 1]));
                    DisplayDt(Convert.ToString(GrdSHun[selectedRow, 1]));
                    TblCtrl.SelectedTab = Add;
                    SW.SWFormButtonStatus(this, "Update");

                }
                else if (GrdSHun.ColSel == 8)
                {
                    SW.SetFunctionalrights("Marketing", "Hundi GRN Entry");
                    StrAction = "Delete";
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
    
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectHundiGrn(Convert.ToString(GrdSHun[selectedRow, 1]), "Delete");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtSSIno.Clear();
                            FillGrid();
                            SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");


                        }

                    }
                }
            }


        }

        private void TxtSSIno_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectHundiGrn(TxtSSIno.Text, "Text");
                if (dt.Rows.Count > 0)
                {
                    GrdSHun.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdSHun);
                }
                else
                {
                    GrdSHun.DataSource = dt;
                    GrdSHun.Refresh();
                }

                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdSHun.Rows.Add();
                    //    GrdSHun[i + 1, 1] = dt.Rows[i]["Sino"].ToString();
                    //    GrdSHun[i + 1, 2] = dt.Rows[i]["SinoDate"].ToString();
                    //    GrdSHun[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                    //    GrdSHun[i + 1, 4] = dt.Rows[i]["CustomerName"].ToString();

                    //}
                
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrl_SelectedIndexChanged(object sender, EventArgs e)
        {
          
          //GrdHun.Rows.Count = 1;
            //GrdSHun.Rows.Count = 2;
            
            //TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //FillGrid();
            if (MdlAuto.CompanyName.ToUpper().Contains("RJ"))
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            else
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
                {
                    TxtFrom.Text = "";
                    MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
                }
            }
            

        }

        private void Btnprocess_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            GrdHun.Rows.Count = 1;
            dt = BL.SelectHundiGrnProcess(TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, "Detailed", TxtLocCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdHun.Rows.Add();
                    GrdHun[i + 1, 1] = dt.Rows[i]["InvoiceNo"].ToString();
                    GrdHun[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                    GrdHun[i + 1, 3] = dt.Rows[i]["PartCode"].ToString();
                    GrdHun[i + 1, 4] = dt.Rows[i]["PartName"].ToString();
                    GrdHun[i + 1, 7] = dt.Rows[i]["Qty"].ToString();
                    GrdHun[i + 1, 11] = dt.Rows[i]["Uom"].ToString();
                    GrdHun[i + 1, 12] = dt.Rows[i]["Amount"].ToString();
                    GrdHun[i + 1, 13] = dt.Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GrdHun);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            if (MdlAuto.CompanyName.ToUpper().Contains("RJ"))
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            else
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
                {
                    TxtFrom.Text = "";
                    MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
                }
            }
            
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }
        //private void ChkQty()
        //{

        //    int SelectRow = GrdHun.Row;
        //    double a = 0.00, b = 0.00, c = 0.00, d = 0.00, e = 0.00;
        //    for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
        //    {

        //        a = Convert.ToDouble(GrdHun[i + 1, 9]);
        //        b = Convert.ToDouble(GrdHun[i + 1, 10]);
        //        c = Convert.ToDouble(a + b);
        //        d = Convert.ToDouble(GrdHun[i + 1, 8]);
        //        e = Convert.ToDouble(GrdHun[i + 1, 7]);
        //        if (d>e)
        //        {
        //            MessageBox.Show("Receiving Qty Should not be greater than DC Qty",SW.strCompanyName);
        //        }

        //        if (c != d)
        //        {
        //            MessageBox.Show("Qty is Missmatch", SW.strCompanyName);
        //            GrdHun[i + 1, 9] = "0.00";
        //            GrdHun[i + 1, 10] = "0.00";
        //            return;
        //        }
        //        else if ((b == 0.00) && (a != 0.00) && (d != 0.00) && (e != 0.00))
        //        {
        //        double RejQty = 0.00;
        //        RejQty = d - a;
        //        GrdHun[i + 1, 10] = RejQty;
        //        }
        //        else if ((b != 0.00) && (a == 0.00) && (d != 0.00) && (e != 0.00))
        //        {
        //            double RewQty = 0.00;
        //            RewQty = d - a;
        //            GrdHun[i + 1, 10] = RewQty;
        //        }
        //    }
        //}
        private void GrdHun_Validated(object sender, EventArgs e)
        {
            int SelectRow = GrdHun.Row;

            double a = 0.00, b = 0.00, c = 0.00, d = 0.00, f = 0.00;
            for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
            {

                a = Convert.ToDouble(GrdHun[i + 1, 9]);
                b = Convert.ToDouble(GrdHun[i + 1, 10]);
                c = Convert.ToDouble(a + b);
                d = Convert.ToDouble(GrdHun[i + 1, 8]);
                f = Convert.ToDouble(GrdHun[i + 1, 7]);
                if (d > f)
                {
                    MessageBox.Show("Receiving Qty Should not be greater than DC Qty", SW.strCompanyName);
                }

                if (c != d)
                {
                    MessageBox.Show("Qty is Missmatch", SW.strCompanyName);
                    GrdHun[i + 1, 9] = "0.00";
                    GrdHun[i + 1, 10] = "0.00";
                    return;
                }
                else if ((b == 0.00) && (a != 0.00) && (d != 0.00) && (f != 0.00))
                {
                    double RejQty = 0.00;
                    RejQty = d - a;
                    GrdHun[i + 1, 10] = RejQty;
                }
                else if ((b != 0.00) && (a == 0.00) && (d != 0.00) && (f != 0.00))
                {
                    double RewQty = 0.00;
                    RewQty = d - a;
                    GrdHun[i + 1, 10] = RewQty;
                }
            }
        }

        private void GrdHun_LeaveCell(object sender, EventArgs e)
        {
             int SelectRow = GrdHun.Row;
             //if ( GrdHun.ColSel == 10)
             //{
                 double a = 0.00, b = 0.00, c = 0.00, d = 0.00, f = 0.00;
                 for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
                 {

                     a = Convert.ToDouble(GrdHun[i + 1, 9]);
                     b = Convert.ToDouble(GrdHun[i + 1, 10]);
                     c = Convert.ToDouble(a + b);
                     d = Convert.ToDouble(GrdHun[i + 1, 8]);
                     f = Convert.ToDouble(GrdHun[i + 1, 7]);
                     if (d > f)
                     {
                         MessageBox.Show("Receiving Qty Should not be greater than DC Qty", SW.strCompanyName);
                         GrdHun[i + 1, 8] = "0.00";
                         return;
                     }
                     else if (a > d)
                     {
                         MessageBox.Show("Rejection qty Should not be greater than accepted qty");
                         GrdHun[i + 1, 9] = "0.00";
                         return;
                     }
                     else if (b > d)
                     {
                         MessageBox.Show("Rework qty Should not be greater than accepted qty");
                         GrdHun[i + 1, 10] = "0.00";
                         return;
                     }
                     else if ((b != 0.00) && (a != 0.00) && (d != 0.00) && (f != 0.00))
                     {
                         if (c != d)
                         {
                             MessageBox.Show("Qty is Missmatch", SW.strCompanyName);
                             GrdHun[i + 1, 9] = "0.00";
                             GrdHun[i + 1, 10] = "0.00";
                             return;
                         }
                     }
                     else if ((b == 0.00) && (a != 0.00) && (d != 0.00) && (f != 0.00))
                     {
                         double RejQty = 0.00;
                         RejQty = d - a;
                         GrdHun[i + 1, 10] = RejQty;
                     }
                     else if ((b != 0.00) && (a == 0.00) && (d != 0.00) && (f != 0.00))
                     {
                         double RewQty = 0.00;
                         RewQty = d - b;
                         GrdHun[i + 1, 9] = RewQty;
                     }
                 }
            // }
        }

        private void GrdHun_Validating(object sender, CancelEventArgs e)
        {
           //Double a = 0.00;
           // Double b = 0.00;
           // Double c = 0.00;
           // Double d = 0.00;            
           // for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
           // {
           //     a = Convert.ToDouble(GrdHun[i + 1, 9]);
           //     b = Convert.ToDouble(GrdHun[i + 1, 10]);
           //     c = Convert.ToDouble(a + b);
           //     d = Convert.ToDouble(GrdHun[i + 1, 8]);
           // }
           // if (c != d)
           // {
           //     StrAction = "Save";                
           // }
           // else
           // {
           //     MessageBox.Show("Qty is Missmatch", SW.strCompanyName);
           // }

            
        }

        private void GrdHun_Validated_1(object sender, EventArgs e)
        {
            int SelectRow = GrdHun.Row;
            if (GrdHun.ColSel == 10)
            {
                double a = 0.00, b = 0.00, c = 0.00, d = 0.00, f = 0.00;
                for (int i = 0; i < GrdHun.Rows.Count - 1; i++)
                {

                    a = Convert.ToDouble(GrdHun[i + 1, 9]);
                    b = Convert.ToDouble(GrdHun[i + 1, 10]);
                    c = Convert.ToDouble(a + b);
                    d = Convert.ToDouble(GrdHun[i + 1, 8]);
                    f = Convert.ToDouble(GrdHun[i + 1, 7]);
                    if (d > f)
                    {
                        MessageBox.Show("Receiving Qty Should not be greater than DC Qty", SW.strCompanyName);
                    }

                    if (c != d)
                    {
                        MessageBox.Show("Qty is Missmatch", SW.strCompanyName);
                        GrdHun[i + 1, 9] = "0.00";
                        GrdHun[i + 1, 10] = "0.00";
                        return;
                    }
                    else if ((b == 0.00) && (a != 0.00) && (d != 0.00) && (f != 0.00))
                    {
                        double RejQty = 0.00;
                        RejQty = d - a;
                        GrdHun[i + 1, 10] = RejQty;
                    }
                    else if ((b != 0.00) && (a == 0.00) && (d != 0.00) && (f != 0.00))
                    {
                        double RewQty = 0.00;
                        RewQty = d - a;
                        GrdHun[i + 1, 10] = RewQty;
                    }
                }

            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            FrmV.Show(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSHun_Click(object sender, EventArgs e)
        {

        }

        private void GrdHun_Click(object sender, EventArgs e)
        {

        }

        private void BtnDtBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    //TxtUyear.Text = DateTime.Now.Year.ToString();                
                //    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                //    if (result == DialogResult.OK) // Test result.
                //    {
                //        string file = openFileDialog1.FileName;

                //        String filename = DialogResult.ToString();
                //        var excelApp = new Excel.Application();
                //        excelApp.Visible = true;
                //        txtfileuploadDt.Text = file;
                //        excelApp.Workbooks.Open(txtfileuploadDt.Text);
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

        private void BtnDtupload_Click(object sender, EventArgs e)
        {

        }

        private void BtnDtBrowse_Click_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //TxtUyear.Text = DateTime.Now.Year.ToString();                
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;

                        String filename = DialogResult.ToString();
                        var excelApp = new Excel.Application();
                        excelApp.Visible = true;
                        txtfileuploadDt.Text = file;
                        excelApp.Workbooks.Open(txtfileuploadDt.Text);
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
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {

            GrdHun.Visible = true;
            GrdHun.DataSource = null;
            //GrdUpload.ReadOnly = true;
            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            connectionString = String.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable DT = new DataTable();
            cmd.Connection = conn;
            //Fetch 1st Sheet Name
            conn.Open();
            DataTable dtSchema;
            dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
            string ExcelSheetName = dtSchema.Rows[0]["TABLE_NAME"].ToString();
            conn.Close();
            //Read all data of fetched Sheet to a Data Table
            conn.Open();
            cmd.CommandText = "SELECT * From [" + ExcelSheetName + "]";
            dataAdapter.SelectCommand = cmd;
            dataAdapter.Fill(DT);
            int row = DT.Rows.Count;
            GrdHun.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    //if (dt.Rows[i]["ItemCode"].ToString() != "")
                    //{
                    GrdHun.Rows.Add();
                    GrdHun[i + 1, 1] = DT.Rows[i]["InvoiceNo"].ToString();
                    GrdHun[i + 1, 2] = DT.Rows[i]["InvoiceDate"].ToString();
                    GrdHun[i + 1, 3] = DT.Rows[i]["PartCode"].ToString();
                    GrdHun[i + 1, 4] = DT.Rows[i]["PartName"].ToString();
                    GrdHun[i + 1, 5] = DT.Rows[i]["GrnNo"].ToString();
                    GrdHun[i + 1, 6] = DT.Rows[i]["GrnDate"].ToString();
                    GrdHun[i + 1, 7] = DT.Rows[i]["DcQty"].ToString();

                    GrdHun[i + 1, 8] = DT.Rows[i]["RectQty"].ToString();
                    GrdHun[i + 1, 9] = DT.Rows[i]["AcctQty"].ToString();
                    GrdHun[i + 1, 10] = DT.Rows[i]["RejQty"].ToString();
                    GrdHun[i + 1, 11] = DT.Rows[i]["Uom"].ToString();
                    GrdHun[i + 1, 12] = DT.Rows[i]["Amount"].ToString();
                    GrdHun[i + 1, 13] = DT.Rows[i]["Remarks"].ToString();
                }
            }
            conn.Close();
            //Bind Sheet Data to GridView
            //gvImportdata.Caption = Path.GetFileName(FilePath);
            //GridGrn.DataSource = dt;
            //GrdHun.Columns[0].ReadOnly = true;
            //GrdHun.Columns[1].ReadOnly = true;
            ////GridGrn.DataBind();
        }

        private void BtnDtupload_Click_1(object sender, EventArgs e)
        {
            //GrdCaliEntryRpt.SendToBack();
            //GridGrn.BringToFront();
            if (BtnSubmit.Text == "&Submit")
            {
                if (txtfileuploadDt.Text != "")
                {
                    string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                    if (Ext == ".xls" || Ext == ".xlsx")
                    {

                        String Path = Convert.ToString(txtfileuploadDt.Text);
                        string item = Convert.ToString(TxtHunSINo.Text);
                        FileCopy(Path,item);
                        FillGridFromExcelSheet(Path, Ext, "yes");
                        txtfileuploadDt.Text = Convert.ToString(UplodeFile);
                        MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                        txtfileuploadDt.Clear();
                    }
                    else
                    {
                        MessageBox.Show("Please upload valid Excel File");
                        GrdHun.DataSource = null;
                    }
                }
                else
                {
                    MessageBox.Show("Please upload Excel File");
                    GrdHun.DataSource = null;
                    //GrdUpload.DataBind();
                }
            }
        }

        private void BtnDtdownload_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {

                    GrdCaliEntryRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);

                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{

            //    if (TxtLocCode.Text != "")
            //    {
            //        GrdCaliEntryRpt.Rows.Count = 1;
            //        GrdCaliEntryRpt.Cols.Count = 13;
            //        //GrdCaliEntryRpt[0, 0] = "Item Code";
            //        GrdCaliEntryRpt[0, 1] = "InvoiceNo";
            //        GrdCaliEntryRpt[0, 2] = "InvoiceDate";
            //        GrdCaliEntryRpt[0, 3] = "PartCode";
            //        GrdCaliEntryRpt[0, 4] = "PartName";
            //        GrdCaliEntryRpt[0, 5] = "GrnNo";
            //        GrdCaliEntryRpt[0, 6] = "GrnDate";
            //        GrdCaliEntryRpt[0, 7] = "DcQty";
            //        GrdCaliEntryRpt[0, 8] = "RectQty";
            //        GrdCaliEntryRpt[0, 9] = "AcctQty";
            //        GrdCaliEntryRpt[0, 10] = "RejQty";
            //        GrdCaliEntryRpt[0, 11] = "Uom";
            //        GrdCaliEntryRpt[0, 12] = "Amount";
            //        GrdCaliEntryRpt[0, 13] = "Remarks";


            //        DataSet DS = new DataSet();
            //        DS = BL.SelectHundiGrn(TxtHunSINo.Text,"Download");
            //        int row = DS.Tables[0].Rows.Count;
            //        if (row > 0)
            //        {
            //            for (int i = 0; i < row; i++)
            //            {
            //                GrdCaliEntryRpt.Rows.Add();

                            
            //                //GrdCaliEntryRpt[i + 1, 0] = DS.Tables[0].Rows[i]["InvoiceNo"].ToString();
            //                GrdCaliEntryRpt[i + 1, 1] = DS.Tables[0].Rows[i]["InvoiceNo"].ToString();
            //                GrdCaliEntryRpt[i + 1, 2] = DS.Tables[0].Rows[i]["InvoiceDate"].ToString();
            //                GrdCaliEntryRpt[i + 1, 3] = DS.Tables[0].Rows[i]["PartCode"].ToString();
            //                GrdCaliEntryRpt[i + 1, 4] = DS.Tables[0].Rows[i]["PartName"].ToString();
            //                GrdCaliEntryRpt[i + 1, 5] = DS.Tables[0].Rows[i]["GrnNo"].ToString();
            //                GrdCaliEntryRpt[i + 1, 6] = DS.Tables[0].Rows[i]["GrnDate"].ToString();
            //                GrdCaliEntryRpt[i + 1, 7] = DS.Tables[0].Rows[i]["DcQty"].ToString();
            //                GrdCaliEntryRpt[i + 1, 8] = DS.Tables[0].Rows[i]["RectQty"].ToString();
            //                GrdCaliEntryRpt[i + 1, 9] = DS.Tables[0].Rows[i]["AcctQty"].ToString();
            //                GrdCaliEntryRpt[i + 1, 10] = DS.Tables[0].Rows[i]["RejQty"].ToString();
            //                GrdCaliEntryRpt[i + 1, 11] = DS.Tables[0].Rows[i]["Uom"].ToString();
            //                GrdCaliEntryRpt[i + 1, 12] = DS.Tables[0].Rows[i]["Amount"].ToString();
            //                GrdCaliEntryRpt[i + 1, 13] = DS.Tables[0].Rows[i]["Remarks"].ToString();

            //            }
            //            // SW.SWRowHeaderNocomp(GrdCaliEntryRpt);
            //        }


            //        MessageBox.Show("Download Process completed", SW.strCompanyName);
            //    }
            //    else
            //    {
            //        MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
            //    }
            //}
        }
        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_ASNNOUpload";

            myexceldataquery = "select INVOICENO,ASNNO,REQNO from [Sheet1$]";

            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ImportExcelDatas3(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_CustomerReciUpload";
            //VoucherNo, GRINDate, ChequeNo, RefDocNo, DocType, BillNo, Debit, Credit
            //RefDocNo	DocType	Inv/BillNo	Date	Debit	Credit

            myexceldataquery = "select REFDOCNO,DOCTYPE,BILLNO,DEBIT,CREDIT from [Sheet1$]";

            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnBrowse_Click(object sender, EventArgs e)
        {
               try
            {
                if (Convert.ToString(c1FlexGrid1[1, 1]) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        TxtFilePath.Text = file;
                        FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                        ImportExcelDatas(TxtFilePath.Text);
                    }

                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectHundiGrnProcess(TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, "FillXcel","");
                   // dt1 = BL.selectHundiUpload("", "FillXcel", "", "", "", "", "", "");


                   
                    int row = dt1.Rows.Count;
                    if (row > 0 && c1FlexGrid1.Rows.Count > 0)
                    {

                        for (int j = 0; j < c1FlexGrid1.Rows.Count - 1; j++)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                if (Convert.ToString(c1FlexGrid1[j + 1,1]) == dt1.Rows[i]["INVOICENO"].ToString())
                                {
                                    c1FlexGrid1[j + 1, 5] = dt1.Rows[i]["ASNNO"].ToString();
                                    c1FlexGrid1[j + 1, 8] = dt1.Rows[i]["REQNO"].ToString();
                                }
                            }
                        }
                    }


 
 
                    MessageBox.Show("Excel Sheet Uploaded Successfully");
              
                }   
            }
            catch (Exception ex)
            {
                if(ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                MessageBox.Show(ex.Message);
                }
            }
        

        }

        private void BtnProcessASN_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            c1FlexGrid1.Rows.Count = 1;
            dt = BL.SelectHundiGrnProcess(Txtcustcode1.Text, fromdate.Text, todate.Text, "ASNNO","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, 1] = dt.Rows[i]["InvoiceNo"].ToString();
                    c1FlexGrid1[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                    c1FlexGrid1[i + 1, 3] = dt.Rows[i]["PartCode"].ToString();
                    c1FlexGrid1[i + 1, 4] = dt.Rows[i]["PartName"].ToString();
                    c1FlexGrid1[i + 1, 7] = dt.Rows[i]["Qty"].ToString();
                   // GrdHun[i + 1, 11] = dt.Rows[i]["Uom"].ToString();
                    //GrdHun[i + 1, 12] = dt.Rows[i]["Amount"].ToString();
                    //GrdHun[i + 1, 13] = dt.Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(c1FlexGrid1);
        }

        private void dateTimePicker4_ValueChanged(object sender, EventArgs e)
        {
            fromdate.Text = Convert.ToDateTime(dateTimePicker4.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(fromdate.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(fromdate.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                fromdate.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            todate.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker3.Text) > SW.SWDateNow())
            {
                todate.Text = "";
            }
        }

        private void Txtcustcode1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
            FrmV.Show(this);
        }

        private void Txtcustcode1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
        }

        private void Txtcustcode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "HUndiGrn");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void BtnSaveAsn_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }

            if (c1FlexGrid1.Rows.Count > 1)
            {
                for (int g = 0; g < c1FlexGrid1.Rows.Count - 1; g++)
                {
                    if( (c1FlexGrid1[g + 1, 5] == "" || c1FlexGrid1[g + 1, 5]==null ) &&( c1FlexGrid1[g + 1, 8] == "" || c1FlexGrid1[g + 1, 8] == null))
                    {
                        c1FlexGrid1.Rows.Remove(g + 1);
                        g--;
                    }
                }
            }
            if (SW.SWFlxGridValidate(c1FlexGrid1))
            {
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    if (StrAction == "Save")
                    {
                       
                        InsertTable1("Insert");
                    }
                    else if (StrAction == "Update")
                    {
                         
                        InsertTable1("Update");
                    }
                }
            }
        }

        private void BtnCancelAsn_Click(object sender, EventArgs e)
        {

        }

      

        private void BtnProcessCustRecipt_Click(object sender, EventArgs e)
        {

        }

       

       

        private void c1FlexGrid1_Click(object sender, EventArgs e)
        {

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTo);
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        private void DtpSI_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        
        

      
      
       

    }
}
