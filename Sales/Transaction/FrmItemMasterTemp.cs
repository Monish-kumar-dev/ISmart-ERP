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
    public partial class FrmItemMasterTemp : Form
    {
         SWOTCommonNew SW = new SWOTCommonNew();
          Blayer BL = new Blayer();
        BarcodeGenerator BG = new BarcodeGenerator();
         int _intIncNo, Incno;
         string FileExtension = "";
         String StrAction, ErrorResult, TmpInc;
         DataTable DtData2 = new DataTable();
         DataTable DtData1 = new DataTable();
         String UplodeFile ,EntryNo= "";   
        public FrmItemMasterTemp()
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
            SW.SWRowHeaderNocomp(GrdItemMasterTemp);
            SW.SWRowHeaderNocomp(GrdSHun);
            SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");          
            FillGrid();
            CodeGen();
            DtpSI.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblRevNo.Visible = false;
            LblRevDate.Visible = false;
            lblRevReason.Visible = false;
            txtCustRev.Visible = false;
            txtRevDt.Visible = false;
            txtRevisionReason.Visible = false;
            ChkRev.Visible = false;
        }
        private void FillGrid()
        {
            try
            {
                GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemp("", "Fill");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSHun.Rows.Add();
                        GrdSHun[i + 1, 1] = dt.Rows[i]["Sino"].ToString();
                        GrdSHun[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["SinoDate"]).ToString("dd/MM/yyyy");
                 
                    }
                }
                SW.SWRowHeaderNocomp(GrdSHun);               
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
                        SW.SWComSearch("ItemMasterTemp", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ItemCode":
                        if (CmbTypeS.Text == "Enquiry")
                        {
                            SW.SWComSearch("ItemMasterTemp", "ItemCode", "ItemCode", TxtEnquiryNo.Text, "", "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("ItemMasterTemp", "WoItemS", "ItemCode", TxtEnquiryNo.Text, "", "", "", "", "", "", "", "");
                        }
                        break;

                    case "SINOEDIT":
                        SW.SWComSearch("ItemMasterTemp", "SINOEDIT", "SINOEDIT", "", "", "", "", "", "", "", "", "");                     
                        break;
                    case "Enquiry":
                        if (CmbTypeS.Text == "Enquiry")
                        {
                            SW.SWComSearch("ItemMasterTemp", "Enquiry", "Enquiry", "", "", "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("ItemMasterTemp", "WorkOrder", "Enquiry", "", "", "", "", "", "", "", "", "");
                        }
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

                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        txtItemname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        String FGQty = "";
                        FGQty = SW.SWGet_Name("Qty", "Tbl_CustPo1Dt", "PartNo", FrmViewNew.listvar);
                        TxtFgQty.Text = FGQty;
                            

                        break;
                    case "SINOEDIT":
                        TxtSSIno.Text = FrmViewNew.listvar;
                        //TxtEnqdate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        break;
                    case "Enquiry":
                        TxtEnquiryNo.Text = FrmViewNew.listvar;
                        TxtEnqdate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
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
            int _intIncNo = SW.SWGetMaxCode("Tbl_ItemMasterTempHd", "IncNo", "", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtEntryNoS.Text =  Convert.ToString(string.Format("{0:D4}", _intIncNo));
            DtpSI.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAcccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

            String com = TxtLocCode.Text + TxtEntryNoS.Text + "/" + TxtAcccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sino", typeof(String)));
            DtData.Columns.Add(new DataColumn("Project", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartID", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubPC", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotPartQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubPartQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("DN", typeof(String)));
            DtData.Columns.Add(new DataColumn("FM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            DtData.Columns.Add(new DataColumn("JapMat", typeof(String)));
            DtData.Columns.Add(new DataColumn("IndMatEng", typeof(String)));
            DtData.Columns.Add(new DataColumn("Priority", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotRawMat", typeof(String)));
            DtData.Columns.Add(new DataColumn("RawmatWght", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("RowNo", typeof(int)));

            for (int i = 0; i < GrdItemMasterTemp.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Sino"] = Convert.ToString(com);
                DRow["RowNo"] = Convert.ToDouble(GrdItemMasterTemp[i + 1, 1]);
                //DRow["RowNo"] = Convert.ToInt32(i + 1);
                DRow["Project"] = Convert.ToString(GrdItemMasterTemp[i + 1,3]);
                DRow["PartID"] = Convert.ToString(GrdItemMasterTemp[i + 1, 4]);
                DRow["SubPC"] = Convert.ToString(GrdItemMasterTemp[i + 1, 5]);
                DRow["DN"] = Convert.ToString(GrdItemMasterTemp[i + 1, 6]);
                DRow["PartName"] = Convert.ToString(GrdItemMasterTemp[i + 1, 7]);
                DRow["JapMat"] = Convert.ToString(GrdItemMasterTemp[i + 1, 8]);
                DRow["IndMatEng"] = Convert.ToString(GrdItemMasterTemp[i + 1, 9]);
                DRow["TotPartQty"] = Convert.ToString(GrdItemMasterTemp[i + 1, 10]);
                DRow["SubPartQty"] = Convert.ToString(GrdItemMasterTemp[i + 1, 11]);
                DRow["MatCode"] = Convert.ToString(GrdItemMasterTemp[i + 1, 12]);
                DRow["FM"] = Convert.ToString(GrdItemMasterTemp[i + 1, 13]);
                DRow["Priority"] = Convert.ToString(GrdItemMasterTemp[i + 1, 14]);
                DRow["Type"] = Convert.ToString(GrdItemMasterTemp[i + 1, 15]);
                DRow["TotRawMat"] = Convert.ToString(GrdItemMasterTemp[i + 1, 16]);
                DRow["RawmatWght"] = Convert.ToString(GrdItemMasterTemp[i + 1, 17]);
                DRow["Status"] = Convert.ToString(GrdItemMasterTemp[i + 1, 18]);
                DRow["Remarks"] = Convert.ToString(GrdItemMasterTemp[i + 1, 19]);
            
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }
            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }
            DtInsert = BL.ItemMasterTemplate(com.ToString(), DtpSI.Text, TxtEntryNoS.Text, DtAllocate, SWOT_MFG.MdlAuto.StrAccYear, Type,
                TxtLocCode.Text, txtfileuploadDt.Text, TxtItemCode.Text, TxtEnquiryNo.Text,TxtEnqdate.Text,CmbTypeS.Text,TxtFgQty.Text,
                 Srevflag, txtCustRev.Text, txtRevDt.Text, txtRevisionReason.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);

                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                TxtLocCode.Clear();
                TxtLocName.Clear();
                TxtSSIno.Clear();
                SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
                StrAction = "Save";
                DtInsert.Rows.Clear();
                GrdItemMasterTemp.DataSource = null;
                CodeGen();
            }
            else
            {
                MessageBox.Show("File Not Uploaded,Kindly Validate the Excel File", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show(DtInsert.Rows[0][0].ToString() + "ErrorNumber ," + DtInsert.Rows[0][1].ToString() + "ErrorSeverity ," + DtInsert.Rows[0][2].ToString() + "ErrorState ," + DtInsert.Rows[0][3].ToString() + "ErrorProcedure ," + DtInsert.Rows[0][4].ToString() + "ErrorLine ," + DtInsert.Rows[0][5].ToString() + "ErrorMessage ,");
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

                if (ChkRev.Checked == false && txtRevisionReason.Text == "")
                {
                    MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                    txtRevisionReason.Focus();
                    return;
                }

            }
         
            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate(GrdItemMasterTemp))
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
            SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";            
                SW.SWFormButtonStatus(this, StrAction);            
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                GrdItemMasterTemp.Rows.Count = 1;
                GrdItemMasterTemp.Rows.Count = 2;
                StrAction = "Save";              
                FillGrid();
                CodeGen();
              
            }

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
            FrmV.Show(this);
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

       

        private void GrdHun_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdItemMasterTemp.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemMasterTemp, GrdItemMasterTemp.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdItemMasterTemp);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItemMasterTemp);
            }
        }
        private void TxtSSIno_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SINOEDIT");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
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
                Callsearch("SINOEDIT");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
        }

        private void TxtSSIno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("SINOEDIT");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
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
            FillGrid();
            TxtSSIno.Focus();
            TxtSSIno.Clear();
        }
        public void DisplayDt(String Sino)
        {
            
            DataTable DT = new DataTable();
            GrdItemMasterTemp.Rows.Count = 1;
            DT = BL.SelectItemMasterTemp(Sino,"SelectDt");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemMasterTemp.Rows.Add();
                    GrdItemMasterTemp[i + 1, 2] = DT.Rows[i]["ItemCode"].ToString();
                    GrdItemMasterTemp[i + 1, 3] = DT.Rows[i]["Project"].ToString();
                    GrdItemMasterTemp[i + 1, 4] = DT.Rows[i]["PartID"].ToString();
                    GrdItemMasterTemp[i + 1, 5] = DT.Rows[i]["SubPC"].ToString();
                    GrdItemMasterTemp[i + 1, 6] = DT.Rows[i]["DN"].ToString();
                    GrdItemMasterTemp[i + 1, 7] = DT.Rows[i]["PartName"].ToString();
                    GrdItemMasterTemp[i + 1, 8] = DT.Rows[i]["JapMat"].ToString();
                    GrdItemMasterTemp[i + 1, 9] = DT.Rows[i]["IndMatEng"].ToString();
                    GrdItemMasterTemp[i + 1, 10] = DT.Rows[i]["TotPartQty"].ToString();
                    GrdItemMasterTemp[i + 1, 11] = DT.Rows[i]["SubPartQty"].ToString();
                    GrdItemMasterTemp[i + 1, 12] = DT.Rows[i]["MatCode"].ToString();
                    GrdItemMasterTemp[i + 1, 13] = DT.Rows[i]["FM"].ToString();
                    GrdItemMasterTemp[i + 1, 14] = DT.Rows[i]["Priority"].ToString();
                    GrdItemMasterTemp[i + 1, 15] = DT.Rows[i]["Type"].ToString();
                    GrdItemMasterTemp[i + 1, 16] = DT.Rows[i]["TotRawMat"].ToString();
                    GrdItemMasterTemp[i + 1, 18] = DT.Rows[i]["Status"].ToString();
                    GrdItemMasterTemp[i + 1, 19] = DT.Rows[i]["Remarks"].ToString();

                    
                   
            }
            SW.SWRowHeaderNocomp(GrdItemMasterTemp);
        }
     }
          public void Displayht(String Sino)
        {
            DataTable DT = BL.SelectItemMasterTemp(Sino, "Select");
            if (DT.Rows.Count > 0)
            {
                string sp = Sino;
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtEntryNoS.Text = sps[0].Substring(Convert.ToInt32(DT.Rows[0]["LocationCode"].ToString().Length));
                TxtAcccyr.Text = DT.Rows[0]["Accyr"].ToString();
                DtpSI.Text = Convert.ToDateTime(DT.Rows[0]["SinoDate"]).ToString("dd/MM/yyyy");
                TxtLocCode.Text = DT.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                TxtEnquiryNo.Text = DT.Rows[0]["EnquiryNo"].ToString();
                TxtEnqdate.Text = Convert.ToDateTime(DT.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy");
                TxtItemCode.Text = DT.Rows[0]["ItemCode"].ToString();
                txtItemname.Text = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", DT.Rows[0]["ItemCode"].ToString());
                CmbTypeS.Text = DT.Rows[0]["FlowType"].ToString();
                txtCustRev.Text = DT.Rows[0]["RevNo"].ToString();
            }

        }

        private void GrdSHun_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdSHun.MouseRow > 0)
            {

                int selectedRow = GrdSHun.Row;
                if (GrdSHun.ColSel == 3)
                {
                    SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    Displayht(Convert.ToString(GrdSHun[selectedRow, 1]));
                    DisplayDt(Convert.ToString(GrdSHun[selectedRow, 1]));
                    TabCtrlItemMasterTemp.SelectedTab = Add;
                    SW.SWFormButtonStatus(this, "Update");

                }
                else if (GrdSHun.ColSel == 4)
                {
                    SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
                    StrAction = "Delete";
                   
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
    
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectItemMasterTemp(Convert.ToString(GrdSHun[selectedRow, 1]), "Delete");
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
                GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemp(TxtSSIno.Text, "TextChanged");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSHun.Rows.Add();
                        GrdSHun[i + 1, 1] = dt.Rows[i]["Sino"].ToString();
                        GrdSHun[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["SinoDate"]).ToString("dd/MM/yyyy");
                    }
                }
                SW.SWRowHeaderNocomp(GrdSHun);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
            FrmV.Show(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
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
            GrdItemMasterTemp.Visible = true;
            SW.SWRowHeaderNocomp(GrdItemMasterTemp);
            GrdItemMasterTemp.DataSource = null;
            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR=Yes;IMEX=1;'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1};IMEX=1;'";
            }
            connectionString = String.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable dt = new DataTable();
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
            dataAdapter.Fill(dt);
            conn.Close();
            GrdItemMasterTemp.DataSource = dt;
            //GrdItemMasterTemp.Cols[10].Visible = false;
            //GrdItemMasterTemp.Cols[11].Visible = false;
            //GrdItemMasterTemp.Cols[12].Visible = false;
            //GrdItemMasterTemp.Cols[13].Visible = false;
            //GrdItemMasterTemp.Cols[14].Visible = false;
            //GrdItemMasterTemp.Cols[15].Visible = false;
            //GrdItemMasterTemp.Cols[16].Visible = false;
            //GrdItemMasterTemp.Cols[17].Visible = false;
            //GrdItemMasterTemp.Cols[18].Visible = false;
            //GrdItemMasterTemp.Cols[19].Visible = false;
            //GrdItemMasterTemp.Cols[20].Visible = false;
            //GrdItemMasterTemp.Cols[21].Visible = false;
            //GrdItemMasterTemp.Cols[22].Visible = false;
        }

        private void BtnDtupload_Click_1(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (txtfileuploadDt.Text != "")
                {
                    string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                    if (Ext == ".xls" || Ext == ".xlsx")
                    {

                        String Path = Convert.ToString(txtfileuploadDt.Text);
                        string item = Convert.ToString(TxtEntryNoS.Text);
                        FileCopy(Path,item);
                        FillGridFromExcelSheet(Path, Ext, "yes");
                        txtfileuploadDt.Text = Convert.ToString(UplodeFile);
                        MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                        txtfileuploadDt.Clear();
                    }
                    else
                    {
                        MessageBox.Show("Please upload valid Excel File");
                        GrdItemMasterTemp.DataSource = null;
                    }
                }
                else
                {
                    MessageBox.Show("Please upload Excel File");
                    GrdItemMasterTemp.DataSource = null;
             
                }
            }
        }

        private void BtnDtdownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                SW.SWRowHeaderNocomp(GrdItemMasterTemp);
                GrdItemMasterTemp.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                string path = sfd.FileName;
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

    
        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_ASNNOUpload";
            myexceldataquery = "select INVOICENO,ASNNO,REQNO from [Sheet1$]";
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
            myexceldataquery = "select REFDOCNO,DOCTYPE,BILLNO,DEBIT,CREDIT from [Sheet1$]";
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
       
        private void Txtcustcode1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
            FrmV.Show(this);
        }

        private void Txtcustcode1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
        }

        private void Txtcustcode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtEnquiryNo.Text != "")
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Workorder No ");
                return;
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                if (TxtEnquiryNo.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Workorder No ");
                    return;
                }
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (TxtEnquiryNo.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Workorder No ");
                    return;
                }
            }
            e.Handled = true;
        }

        private void textBox2_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Enquiry");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
            FrmV.Show(this);
        }

        private void TxtEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("Enquiry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
        }

        private void TxtEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("Enquiry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TabCtrlItemMasterTemp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabCtrlItemMasterTemp.SelectedTab.Text == "Edit")
                {
                    if (GrdItemMasterTemp.Rows.Count > 1)
                    {
                        SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
                        DtData1.Rows.Clear();
                        GrdItemMasterTemp.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        GrdItemMasterTemp.Rows.Count = 2;
                        FillGrid();
                       
                    }
                    else
                    {
                        FillGrid();
                    }
                }


                else
                {
                 
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Tool Maintenance", "Item Master Template");
                        DtData1.Rows.Clear();
                        GrdItemMasterTemp.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdItemMasterTemp.Rows.Count = 2;
                       
                    }
                    if (StrAction == "Update")
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        ChkRev.Visible = true;
                    }
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            String FgItemCode, EnquiryNo = "";
            FgItemCode = Convert.ToString(TxtItemCode.Text);
            EnquiryNo = Convert.ToString(TxtEnquiryNo.Text);
            FrmGenerateBom GenerateBom = new FrmGenerateBom(EnquiryNo, FgItemCode);
            //GenerateBom.Dock = DockStyle.None;
            GenerateBom.Location = new Point(1, 0);
            GenerateBom.StartPosition = FormStartPosition.CenterParent;
            GenerateBom.Show();
            GenerateBom.BringToFront();
        }

        private void TxtEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Enquiry");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemp");
            FrmV.Show(this);
        }

        private void CmbTypeS_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbTypeS.Text == "Work Order")
            {
                label14.Text = "Work Order :";
            }
            else
            {
                label14.Text = "Enquiry No :";
            }

        }

         

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void Btndownload_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdItemMasterTemp.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);


                }
            }
        }

        private void FrmItemMasterTemp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Tool", "Item Master Template");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private bool ProductionCheck()
        //{
        //    String ItemCode, Scope, MatReqCheck = "";
        //    bool ProductionCheck = true;
        //    for (int i = 0; i < GrdItemMasterTemp.Rows.Count - 1; i++)
        //    {
        //        ItemCode = Convert.ToString(GrdItemMasterTemp[i + 1, 12]);
        //        MatReqCheck = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "ItemCode", ItemCode);
        //        if (MatReqCheck != "")
        //        {
        //            MessageBox.Show("This Item Moved To Production Can't Change the SCOPE..");
        //            ProductionCheck = false;
        //        }

        //        else
        //        {
        //            ProductionCheck = true;
        //        }

        //    }
            
        //    return ProductionCheck;
        //}

        private void ProductionCheck()
        {
            //int Selectedrow = GrdItemMasterTemp.Row;
            //String ItemCode, Scope, MatReqCheck = "";
            //if (TabCtrlItemMasterTemp.SelectedTab.Text == "Add")
            //{

            //    ItemCode = Convert.ToString(GrdItemMasterTemp[Selectedrow, "PartCode"]);
            //    MatReqCheck = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "ItemCode", ItemCode);
            //    if (MatReqCheck != "")
            //    {
            //        MessageBox.Show("This Item : " + ItemCode + " Moved To Production Can't be Change the SCOPE..");
            //        return;
            //    }
            //    else
            //    {

            //    }
            //}

            //}

        }
        private void GrdItemMasterTemp_Leave(object sender, EventArgs e)
        {
            //ProductionCheck();
        }

        private void GrdItemMasterTemp_EnterCell(object sender, EventArgs e)
        {
            //ProductionCheck();
        }

        private void GrdItemMasterTemp_LeaveCell(object sender, EventArgs e)
        {
            ProductionCheck();
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                LblRevDate.Visible = true;
                lblRevReason.Visible = true;
                txtCustRev.Visible = true;
                txtRevDt.Visible = true;
                txtRevisionReason.Visible = true;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_ItemMasterTempDtReVision where ItemCode='" + TxtItemCode.Text + "'", con);
                SDA.Fill(DS, "Tbl_ItemMasterTempDtReVision");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                con.Close();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
        }


    }
}
