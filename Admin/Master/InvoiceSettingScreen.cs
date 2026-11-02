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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class InvoiceSettingScreen : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult, TmpInc, Flag1;
        String FlagType; 
        int IncNo;
        public InvoiceSettingScreen()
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

        private void SettingScreenNew_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SetFunctionalrights("Admin", "InvoiceSettingScreen");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void InsertGrade(String FlagType)
        {
            int Flag = 0;
            if (ChkStk.Checked == true || ChkStk.Checked == true)
            {
                Flag = 1;
            }
            else
            {
                Flag = 0;
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            String com = CboInvType.Text;

            DtData.Columns.Add("InvoiceType", typeof(String));
            DtData.Columns.Add(new DataColumn("Manufacturing", typeof(String)));
            DtData.Columns.Add(new DataColumn("Labour", typeof(String)));
            DtData.Columns.Add(new DataColumn("Scrap", typeof(String)));
            DtData.Columns.Add(new DataColumn("Supplementry", typeof(String)));
            DtData.Columns.Add(new DataColumn("General", typeof(String)));
            DtData.Columns.Add(new DataColumn("Trading", typeof(String)));

            DtData.Columns.Add(new DataColumn("Service", typeof(String)));
            DtData.Columns.Add(new DataColumn("Tool", typeof(String)));
            DtData.Columns.Add(new DataColumn("Npd", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerScrap", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(String)));
            DtData.Columns.Add(new DataColumn("Multiple PO", typeof(String)));
            DtData.Columns.Add(new DataColumn("Multiple DC", typeof(String)));




            for (int i = 0; i < GridInvoice.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InvoiceType"] = com.ToString();
                if (Convert.ToBoolean(GridInvoice[i + 1, 1]) == true)
                {
                    DRow["Manufacturing"] = 1;
                }
                else
                {
                    DRow["Manufacturing"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 2]) == true)
                {
                    DRow["Labour"] = 1;
                }
                else
                {
                    DRow["Labour"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 3]) == true)
                {
                    DRow["Scrap"] = 1;
                }
                else
                {
                    DRow["Scrap"] = 0;
                }

                if (Convert.ToBoolean(GridInvoice[i + 1, 4]) == true)
                {
                    DRow["Supplementry"] = 1;
                }
                else
                {
                    DRow["Supplementry"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 5]) == true)
                {
                    DRow["General"] = 1;
                }
                else
                {
                    DRow["General"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 6]) == true)
                {
                    DRow["Trading"] = 1;
                }
                else
                {
                    DRow["Trading"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 7]) == true)
                {
                    DRow["Service"] = 1;
                }
                else
                {
                    DRow["Service"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 8]) == true)
                {
                    DRow["Tool"] = 1;
                }
                else
                {
                    DRow["Tool"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 9]) == true)
                {
                    DRow["Npd"] = 1;
                }
                else
                {
                    DRow["Npd"] = 0;
                }
                if (Convert.ToBoolean(GridInvoice[i + 1, 10]) == true)
                {
                    DRow["CustomerScrap"] = 1;
                }
                else
                {
                    DRow["CustomerScrap"] = 0;
                }
                //if (Convert.ToBoolean(GridInvoice[i + 1, 12]) == true)
                //{
                //    DRow["Multiple PO"] = 1;
                //}
                //else
                //{
                //    DRow["Multiple PO"] = 0;
                //}
                //if (Convert.ToBoolean(GridInvoice[i + 1, 13]) == true)
                //{
                //    DRow["Multiple DC"] = 1;
                //}
                //else
                //{
                //    DRow["Multiple DC"] = 0;
                //}
                  
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            dt.Rows.Clear();
             int   z = ChkTaxRoundOff.Checked==true  ? z = 1 : z = 0;
             int E = checkBox1.Checked == true ? E = 1 : E = 0;

            dt = BL.Invoicesettingscreen(FlagType, TxtPrefix.Text, CmpInvoice.Text, TxtSurfix.Text, TxtIncReset.Text, Flag.ToString()
                , SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), CboInvType.Text,
                DtAllocate, CmpInvoiceReset.Text, cboContinusType.Text, CboJobcardSelect.Text, CmbLocationG.Text, CmbLocNoType.Text,
                CmbLOcType.Text, z, CmbMulPo.Text, CmboMultiDc.Text, TxtReportName.Text, TxtPrintReportName.Text, TxtPreviewReportName.Text, cmbStockType.Text, Cmttype.Text,
                CmbSignaturePassWord.Text, E, cmbexport.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);            
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        
       
     

        private void SettingScreenNew_Load(object sender, EventArgs e)
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.Invoicesettingscreenselectdt("LocationCode", "","","");
            if (dt45.Rows.Count > 0)
            {
                CmbLocationG.Items.Clear();

              
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbLocationG.Items.Add(dt45.Rows[i]["LocationCode"].ToString());
                }
                
               
                InvoiceType();
            }
            LoadDataAccounts();
            SW.SWRowHeaderNoComp(Flexgridclassic);
            Flexgridclassic.AllowEditing = true;
           // Flexgridclassic.ColumnCollection[1].AllowEditing = true;
        }

        private void InvoiceType()
        {

            DataTable dt45 = new DataTable();
            dt45 = BL.Invoicesettingscreenselectdt("LocationCode", "","","");
            if (dt45.Rows.Count > 0)
            {
                CmbLOcType.Items.Clear();
              
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbLOcType.Items.Add(dt45.Rows[i]["LocationCode"].ToString());
                }

              
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertGrade(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertGrade(StrFlagtype);
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
         {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtIncReset.Text=="")
                {
                    MessageBox.Show("Reset is Empty");
                    return;
                }
                if (CmpInvoiceReset.Text == "")
                {
                    MessageBox.Show("InvoiceResetType is Empty");
                    return;
                }
                if (CmpInvoiceReset.Text == "Continue")
                {
                    if (cboContinusType.Text == "")
                    {
                        MessageBox.Show("InvoiceType Continue is Empty");
                        return;
                    }

                }
                else
                {
                    cboContinusType.Text = "";
                }
                if (ChkStk.Checked == true)
                {
                    if (CboJobcardSelect.Text == "")
                    {
                        MessageBox.Show("Select Jobcard is Empty");
                        return;
                    }
                    if (cmbStockType.Text == "")
                    {
                        MessageBox.Show("Select Anyone Stock Type");
                        cmbStockType.Focus();
                        return;
                    }
                }
                else
                {
                    CboJobcardSelect.Text = "";
                }


                if (CmbLocationG.Text == "")
                {
                    MessageBox.Show("Select Location is Empty");
                    return;
                }
                if (CmbLocNoType.Text == "Continue")
                {
                    if (CmbLOcType.Text == "")
                    {
                        MessageBox.Show("Location  is Empty");
                        return;
                    }

                }
                else
                {
                    CmbLOcType.Text = "";
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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

        private void CmpInvoiceReset_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmpInvoiceReset.Text == "Continue")
            //{
            //    label8.Visible = true;
            //    cboContinusType.Visible = true;
            //    cboContinusType.Text = "";
            //}
            //else
            //{
            //    label8.Visible = false ;
            //    cboContinusType.Visible = false;
            //    cboContinusType.Text = "";
            //}
            if (CmpInvoiceReset.Text == "Continue" && CboInvType.Text == "Export")
            {
                label86.Visible = true;
                cmbexport.Visible = true;
                label8.Visible = false;
                cboContinusType.Visible = false;
            }

            else
            {
                if (CmpInvoiceReset.Text == "Continue" && CboInvType.Text != "Export")
                {
                    label8.Visible = true;
                    cboContinusType.Visible = true;
                    label86.Visible = false;
                    cmbexport.Visible = false;
                    cboContinusType.Text = "";
                } 

                else
                {
                    label8.Visible = false;
                    cboContinusType.Visible = false;
                    cboContinusType.Text = "";
                }
            }
              
           
        }

        private void TxtIncReset_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtIncReset.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
                {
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LocationCode":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "LocationCode", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Ope":
                    SW.SWComSearch("select distinct OperationCode,OperationName from Tbl_operation", "Ope", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
               
            
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                //case "LocationCode":
                //    TxtLocationCode.Text = FrmView.listvar;
                //    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", FrmView.listvar);
                //    break;
                case "Ope":
                    int RowCount1 = FlexGridOperation.Row;
                    if ((FlexGridOperation.Row + 1) == RowCount1)
                        {
                            if (SW.SWFlexGridCheckReapted(FlexGridOperation, FrmView.listvar, 1))
                            {
                                RowCount1 = FlexGridOperation.Row;
                                FlexGridOperation[RowCount1 - 1, 1] = FrmView.listvar;
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            int selectRow1 = FlexGridOperation.Row;
                            if (SW.SWFlexGridCheckReapted(FlexGridOperation, FrmView.listvar, 1))
                            {
                                FlexGridOperation[selectRow1, 1] = FrmView.listvar;
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                            }
                        }
                    SW.SWRowHeaderNocomp(FlexGridOperation);
                    break;
             
            }
        }
        public void ChangeRecordAccounts (String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTableAccounts(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTableAccounts(StrFlagtype);
            }
        }
        public void LoadDataAccounts()
        {
            DataTable dt = new DataTable();
            dt = BL.SettingData("fill", "", "", "", "","","","");
            if (dt.Rows.Count > 0)
            {
                CmbBudget.Text = dt.Rows[0]["Budget"].ToString();
                CmbAccSerialNo.Text = dt.Rows[0]["AccSerialNo"].ToString();
                CmbAccApplicable.Text = dt.Rows[0]["AccApplicable"].ToString();
                CmpHundi.Text = dt.Rows[0]["HundiGrnApplicaple"].ToString();
                CmbAccCodeFormat.Text = Convert.ToString(dt.Rows[0]["AccountCodeFormat"]);
            }

        }
        public void LoadStoresData()
        {

        }
        private void InsertTableAccounts(String StrFlagtype)
        {
            dt = BL.SettingData("Insert", CmbBudget.Text, CmbAccSerialNo.Text, CmbAccApplicable.Text, MdlAuto.StrUserName, CmbLedgerMap.Text, CmpHundi.Text,CmbAccCodeFormat.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "Setting Screen");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbAccApplicable.SelectedIndex = -1;
                CmbAccSerialNo.SelectedIndex = -1;
                CmbBudget.SelectedIndex = -1;
                LoadDataAccounts();
                string s = SW.SWGet_Name("AccSerialNo", "Tbl_SettingsScreen", "1", "1");
                if (s == "Monthly")
                {
                    MdlAuto.AccSerialNo = 0;
                }
                else if (s == "Yearly")
                {
                    MdlAuto.AccSerialNo = 1;
                }

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void CboInvType_SelectedIndexChanged(object sender, EventArgs e)
        {

            TxtPrefix.Text = "";
            TxtIncReset.Text = "";
            TxtSurfix.Text = "";
            CmpInvoice.Text = "";
            CmpInvoiceReset.Text = "";
            ChkStk.Checked = false;
            TxtReportName.Text = "";
            TxtPrintReportName.Text = "";
            TxtPreviewReportName.Text = "";
                DataTable  dt = new DataTable();
                if (CmpInvoiceReset.Text == "Individual")
            {
                dt = BL.Invoicesettingscreenselectdt("SelectHd", CboInvType.Text,CmbLocationG.Text,"" );
            }
            else{
                   dt = BL.Invoicesettingscreenselectdt("SelectHdSetting", CboInvType.Text,CmbLocationG.Text,"" );
            }
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    TxtPrefix.Text = dt.Rows[0]["InvoicePrefix"].ToString();
                    TxtIncReset.Text = dt.Rows[0]["InvoiceReSet"].ToString();
                    TxtSurfix.Text = dt.Rows[0]["InvoiceSuffix"].ToString();
                    CmpInvoice.Text = dt.Rows[0]["InvoiceMiddle"].ToString();

                    if (dt.Rows[0]["Stock"].ToString() == "1")
                    {
                        ChkStk.Checked = true;
                    }
                    CmpInvoiceReset.Text = dt.Rows[0]["InvoiceNoType"].ToString();

                    cboContinusType.Text = dt.Rows[0]["ContinusType"].ToString();

                    CboJobcardSelect.Text = dt.Rows[0]["JobcardSelect"].ToString();
                    CmbLocationG.Text = dt.Rows[0]["LocationCode"].ToString();
                    CmbLocNoType.Text = dt.Rows[0]["LocationNoType"].ToString();
                    CmbLOcType.Text = dt.Rows[0]["LocationType"].ToString();
                    CmbMulPo.Text = dt.Rows[0]["MultiplePO"].ToString();
                    CmboMultiDc.Text = dt.Rows[0]["MultipleDC"].ToString();
                    TxtReportName.Text = dt.Rows[0]["ReportName"].ToString();
                    TxtPrintReportName.Text = dt.Rows[0]["PrintReportName"].ToString();
                    TxtPreviewReportName.Text = dt.Rows[0]["PreviewReportName"].ToString();
                    if (CboInvType.Text == "Export")
                    {
                        label49.Visible = true;
                        Cmttype.Visible = true;
                    }
                    else
                    {
                        label49.Visible = false;
                        Cmttype.Visible = false;
                    }
                    Cmttype.Text = dt.Rows[0]["InvoiceType"].ToString();
                 
                    if (CmpInvoiceReset.Text == "Continue")
                    {
                        label8.Visible = true;
                        cboContinusType.Visible = true;
                        cboContinusType.Text = "";
                        TxtIncReset.ReadOnly = true;
                    }
                    else
                    {
                        TxtIncReset.ReadOnly = false;
                        label8.Visible = false;
                        cboContinusType.Visible = false;
                        cboContinusType.Text = "";
                    }

                    cmbStockType.Text = dt.Rows[0]["StockType"].ToString();
                  ChkTaxRoundOff.Checked=  dt.Rows[0]["RoundOff"].ToString() == "1" ? ChkTaxRoundOff.Checked = true : ChkTaxRoundOff.Checked = false;
                    

                }
                        
                    
        
        }

        private void CmpInvoiceReset_Validating(object sender, CancelEventArgs e)
        {
            if (CmpInvoiceReset.Text == "Continue")
            {
                label8.Visible = true;
                cboContinusType.Visible = true;
                cboContinusType.Text = "";
                TxtIncReset.ReadOnly = true;
            }
            else
            {
                TxtIncReset.ReadOnly = false;
                label8.Visible = false;
                cboContinusType.Visible = false;
                cboContinusType.Text = "";
            }
        }

        private void ChkStk_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStk.Checked == true)
            {
                if (CboJobcardSelect.Text != "") CboJobcardSelect.Text = "";

            }
            if (ChkStk.Checked == false) CboJobcardSelect.Text = "";
            
        }

        private void cboContinusType_SelectedIndexChanged(object sender, EventArgs e)
        {

              TxtIncReset.Text = "";
               DataTable  dt = new DataTable();
               dt = BL.Invoicesettingscreenselectdt("SelectHd", cboContinusType.Text,CmbLocationG.Text,"" );
                int row = dt.Rows.Count;
                if (row > 0)
                {                    
                    TxtIncReset.Text = dt.Rows[0]["InvoiceReSet"].ToString();
                }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbLocNoType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmbLocNoType.Text == "Individual")
            //{
              
            //}
            //else
            //{
            //    InvoiceType();

            //}
        }

        private void CmbLocationG_SelectedIndexChanged(object sender, EventArgs e)
        {
            
                        
        }
        public void ChangeRecord1(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertProduction(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertProduction(StrFlagtype);
            }
        }
        private void InsertProduction(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DtInsert = BL.Productionsettingscreen(FlagType, CmpProduction.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), CboBomType.Text, CmpInspectionddf.Text, TxtEntryDt.Text, cmbbatch.Text,ChkDTimeInt.Text,ChkPrdEntStMandoratory.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnProduction_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

               
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord1(StrAction);
                    }
               

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnCancelProduction_Click(object sender, EventArgs e)
        {
            CmpProduction.SelectedIndex = -1;
        }

        private void BtnSubAccounts_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubAccounts.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordAccounts(StrAction);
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

        private void InsertTablePurchase(String FlagType)
        {
            DataTable DtInsert = new DataTable();

            int FlagSupplier = 0;
            if (ChkSchedule.Checked == true || ChkSchedule.Checked == true)
            {
                FlagSupplier = 1;
            }
            else
            {
                FlagSupplier = 0;
            }
            int FlagSC = 0;
            if (ChkSC.Checked == true || ChkSC.Checked == true)
            {
                FlagSC = 1;
            }
            else
            {
                FlagSC = 0;
            }

            int FlagsupplierAuto = 0;
            if (ChkSupplierAuto.Checked == true || ChkSupplierAuto.Checked == true)
            {
                FlagsupplierAuto = 1;
            }
            else
            {
                FlagsupplierAuto = 0;
            }

            int FlagsupplierF1 = 0;
            if (ChkSupplierF1.Checked == true || ChkSupplierF1.Checked == true)
            {
                FlagsupplierF1 = 1;
            }
            else
            {
                FlagsupplierF1 = 0;
            }
            int FlagScAuto = 0;
            if (ChkScAuto.Checked == true || ChkScAuto.Checked == true)
            {
                FlagScAuto = 1;
            }
            else
            {
                FlagScAuto = 0;
            }
            int FlagSCF1 = 0;
            if (ChkScF1.Checked == true || ChkScF1.Checked == true)
            {
                FlagSCF1 = 1;
            }
            else
            {
                FlagSCF1 = 0;
            }

            int SCWithoutMap = 0;
            if (ChkSCWithMap.Checked == true || ChkSCWithMap.Checked == true)
            {
                SCWithoutMap = 1;
            }
            else
            {
                SCWithoutMap = 0;
            }
            int SupWithoutMap = 0;
            if (ChkSupWithMap.Checked == true || ChkSupWithMap.Checked == true)
            {
                SupWithoutMap = 1;
            }
            else
            {
                SupWithoutMap = 0;
            }
            int TermCondMandatory = 0;

            if (ChkTermMandatory.Checked == true )
            {
                TermCondMandatory = 1;
            }
            else
            {
                TermCondMandatory = 0;
            }


            DtInsert = BL.Purchasesettingscreen(FlagType, FlagSupplier.ToString(), SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagSC.ToString(), CmpPurchase.Text, FlagsupplierAuto.ToString(),
               FlagsupplierF1.ToString(), FlagScAuto.ToString(), FlagSCF1.ToString(), CMPreport.Text, SCWithoutMap, CmbPurIndSup.Text,
               CmbApprovedPo.Text, CmbPoPrint.Text, CmpScPoAttach.Text, SupWithoutMap, TermCondMandatory.ToString(), CmbMRP.Text, CmbSCMapping.Text,CmbMRPMinStq.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void ChangeRecordPurchase(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTablePurchase(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTablePurchase(StrFlagtype);
            }
        }
        public void ChangeRecordQuality(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTableQuality(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTableQuality(StrFlagtype);
            }
        }
        private void InsertTableQuality(String FlagType)
        {
            DataTable DtInsert = new DataTable();
             DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustomerBasedReport", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReportName", typeof(String)));
             DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
             for (int i = 1; i < Flexgridclassic.Rows; i++)
             {
                 DRow = DtData.NewRow();
                 DRow["CustomerBasedReport"] = CmpInspection.Text;
                 DRow["ReportName"] = Convert.ToString(Flexgridclassic[i, 1]);
                 DRow["SINO"] = Convert.ToInt32(i + 1);

                 DtData.Rows.Add(DRow);
                 DtAllocate = DtData;
             }

             DataTable DtData1 = new DataTable();
             DataTable DtAllocate1 = new DataTable();

             DataRow DRow1 = null;
             DtData1.Columns.Add(new DataColumn("CustomerBasedReport", typeof(String)));
             DtData1.Columns.Add(new DataColumn("OperationCode", typeof(String)));
             DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
             for (int i = 1; i < FlexGridOperation.Rows; i++)
             {
                 DRow1 = DtData1.NewRow();
                 DRow1["CustomerBasedReport"] = CmpInspection.Text;
                 DRow1["OperationCode"] = Convert.ToString(FlexGridOperation[i, 1]);
                 DRow1["SINO"] = Convert.ToInt32(i + 1);

                 DtData1.Rows.Add(DRow1);
                 DtAllocate1 = DtData1;
             }
               string ScInspection = "";
               if (ChkScInspection.Checked == true)
               {
                   ScInspection = "1";
               }
               else
               {
                   ScInspection = "0";
               }
               string DynamicPara = "";
               if (ChkDynamic.Checked == true)
               {
                   DynamicPara = "1";
               }
               else
               {
                   DynamicPara = "0";
               }

               DtInsert = BL.Qualitysettingscreen(FlagType, CmpInspection.Text, SWOT_MFG.MdlAuto.StrUserName,
                   (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, ScInspection, DtAllocate1, DynamicPara, CmpPreINsp.Text, CmbFinalProductRequest.Text);

             StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnPurchase_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordPurchase(StrAction);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void CmpInspection_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmpInspection.Text == "Yes")
            {
                Flexgridclassic.Visible = true;
            }
            else
            {
                Flexgridclassic.Visible = false;
                Flexgridclassic.Rows = 1;
            }
        }

        private void BtnSaveQuality_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordQuality(StrAction);
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnCancelQuality_Click(object sender, EventArgs e)
        {
            CmpInspection.SelectedIndex = -1;
            Flexgridclassic.Rows = 1;
        }

        private void Flexgridclassic_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (Flexgridclassic.Rows > 1)
                {
                    SW.C1RowDelete(Flexgridclassic);
                    SW.SWRowHeaderNocomp(Flexgridclassic);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(Flexgridclassic);
                SW.SWRowHeaderNocomp(Flexgridclassic);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(Flexgridclassic, Flexgridclassic.Cols ,13);
                SW.SWRowHeaderNoComp(Flexgridclassic);
            }
              
        }

        private void TabControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TabControl.SelectedTab == Quality)
            {
                Flexgridclassic.Rows = 1;
                FlexGridOperation.Rows = 1;
                DataSet dt = new DataSet();
                dt = BL.Qualitysettingscreen("Selecthd","");
                DataSet dtope = BL.Qualitysettingscreen("Selectdt", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    CmpInspection.Text = dt.Tables[0].Rows[0]["CustomerBasedReport"].ToString();
                    CmpPreINsp.Text = dt.Tables[0].Rows[0]["Preinsp"].ToString();
                    CmbFinalProductRequest.Text = dt.Tables[0].Rows[0]["FinalProductRequsition"].ToString();
               
                    for (int i = 0; i < row; i++)
                    {

                        Flexgridclassic.Rows += 1;
                        Flexgridclassic[Flexgridclassic.Rows - 1, 0] = i + 1;
                        Flexgridclassic[Flexgridclassic.Rows - 1, 1] = dt.Tables[0].Rows[i]["ReportName"].ToString();
                        //Flexgridclassic[Flexgridclassic.Rows - 1, 2] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCInspection"]) == 1)
                        {
                            ChkScInspection.Checked = true;
                        }
                        else
                        {
                            ChkScInspection.Checked = false;

                        }
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["DynamicPara"]) == 1)
                        {
                            ChkDynamic.Checked = true;
                        }
                        else
                        {
                            ChkDynamic.Checked = false;

                        }

                        
                        
                    }
                }
                else
                {
                    Flexgridclassic.Rows = 2;
                }
                int row1 = dtope.Tables[0].Rows.Count;
                if (row1 > 0)
                {
                    for (int i = 0; i < row1; i++)
                    {
                        FlexGridOperation.Rows += 1;
                        FlexGridOperation[FlexGridOperation.Rows - 1, 0] = i + 1;
                        FlexGridOperation[FlexGridOperation.Rows - 1, 1] = dtope.Tables[0].Rows[i]["OperationCode"].ToString();
                    }
                }
                else
                {
                    FlexGridOperation.Rows = 2;
                }
           
            }
            if (TabControl.SelectedTab == Purchase)
            {
                DataSet dt = new DataSet();
                dt = BL.Purchasesettingscreenselectdt("Selecthd", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplierSchedule"]) == 1)
                        {
                            ChkSchedule.Checked = true;
                        }
                        else
                        {
                            ChkSchedule.Checked = false;

                        }
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SubConSchedule"]) == 1)
                    {
                        ChkSC.Checked = true;
                    }
                    else
                    {
                        ChkSC.Checked = false;
                    }

                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemAuto"]) == 1)
                    {
                        ChkSupplierAuto.Checked = true;
                    }
                    else
                    {
                        ChkSupplierAuto.Checked = false;
                    }
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                    {
                        ChkSupplierF1.Checked = true;
                    }
                    else
                    {
                        ChkSupplierF1.Checked = false;

                    }
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemAuto"]) == 1)
                    {
                        ChkScAuto.Checked = true;
                    }
                    else
                    {
                        ChkScAuto.Checked = false;
                    }
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCitemF1"]) == 1)
                    {
                        ChkScF1.Checked = true;
                    }
                    else
                    {
                        ChkScF1.Checked = false;
                    }
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["SCWithoutMap"]) == 1)
                    {
                        ChkSCWithMap.Checked = true;
                    }
                    else
                    {
                        ChkSCWithMap.Checked = false;
                    }
                    CmpPurchase.Text = Convert.ToString(dt.Tables[0].Rows[0]["PurchaseindPOExcess"]);
                    CMPreport.Text = Convert.ToString(dt.Tables[0].Rows[0]["SupplierpoReport"]);
                    CmpScPoAttach.Text = Convert.ToString(dt.Tables[0].Rows[0]["ScPOAttach"]);
                }
            }
            if (TabControl.SelectedTab == Stores)
            {
                Flexgridclassic.Rows = 1;
                DataSet dt = new DataSet();
                dt = BL.Storessettingscreen("Selecthd", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    TxtTolerancePer.Text = dt.Tables[0].Rows[0]["TolerancePer"].ToString();
                    CmbGateinward.Text = Convert.ToString(dt.Tables[0].Rows[0]["GateInwardApplicable"]);
                    CmpTrayApplicable.Text = Convert.ToString(dt.Tables[0].Rows[0]["ScdcTrayApplicable"]);

                    ChkDcCheck.Checked = Convert.ToInt32(dt.Tables[0].Rows[0]["DcCheck"]) == 1 ? true : false;
                    ChkLocation.Checked = Convert.ToInt32(dt.Tables[0].Rows[0]["LocationBased"]) == 1 ? true : false;
                    CmbSCDCScItemS.Text = Convert.ToString(dt.Tables[0].Rows[0]["SCItemOperation"]);
                    CmpSubAssmlyIssue.Text = dt.Tables[0].Rows[0]["SubAssmlyIssue"].ToString();
                    CmbFinalProductIssue.Text = dt.Tables[0].Rows[0]["FinalProductIssue"].ToString();
                    //if (Convert.ToInt32(dt.Tables[0].Rows[0]["DcCheck"]) == 1)
                    //{
                    //    ChkDcCheck.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkDcCheck.Checked = false;

                    //}
                }


            }
            if (TabControl.SelectedTab == Production)
            {
             
                DataSet dt = new DataSet();
                dt = BL.Productionsettingscreenselectdt("Selecthd", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    CmpProduction.Text = dt.Tables[0].Rows[0]["ProductionEntry"].ToString();
                    CboBomType.Text = Convert.ToString(dt.Tables[0].Rows[0]["BomType"]);
                    CmpInspectionddf.Text = Convert.ToString(dt.Tables[0].Rows[0]["RejInprocessReq"]);
                    TxtEntryDt.Text = Convert.ToString(dt.Tables[0].Rows[0]["EffectiveDate"]);
                    cmbbatch.Text = Convert.ToString(dt.Tables[0].Rows[0]["Batchno"]);
                }

            }
          
            if (TabControl.SelectedTab == Sales)
            {
                Flexgridclassic.Rows = 1;
                DataSet dt = new DataSet();
                dt = BL.Salessettingscreen("Selecthd", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    CmpPoLineNo.Text = dt.Tables[0].Rows[0]["PolineNo"].ToString();
                    CmbAcc.Text = Convert.ToString(dt.Tables[0].Rows[0]["AccountsHosting"]);
                    cmpTCSCalculation.Text = dt.Tables[0].Rows[0]["TCSCalculation"].ToString();
                    //if (string.IsNullOrEmpty(Convert.ToString(dt.Tables[0].Rows[0]["MappingCustomer"]) == "1"))

                 //      // if (Convert.ToInt32(dt.Tables[0].Rows[0]["MappingCustomer"]) =="")
                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["MappingCustomer"]) == 1)
                    {
                        ChkMapping.Checked = true;
                    }
                    else
                    {
                        ChkMapping.Checked = false;
                    }
                    ChkAutoReview.Checked = Convert.ToInt32(dt.Tables[0].Rows[0]["AutoReview"]) == 1 ? true : false;

                 //ChkInvoice.Checked = Convert.ToInt32(dt.Tables[0].Rows[0]["ScheduleInvoive"]) == 1 ? true : false;

                 if (Convert.ToInt32(dt.Tables[0].Rows[0]["ScheduleInvoive"]) == 1)
                 {
                     ChkInvoice.Checked = true;
                 }
                 else
                 {
                     ChkInvoice.Checked = false;

                 }
                 if (Convert.ToInt32(dt.Tables[0].Rows[0]["MultipleRate"]) == 1)
                 {
                     ChckMultiRate.Checked = true;
                 }
                 else
                 {
                     ChckMultiRate.Checked = false;

                 }
                 if (Convert.ToInt32(dt.Tables[0].Rows[0]["AttchDoc"]) == 1)
                 {
                     ChkAttachedStatic.Checked = true;
                 }
                 else
                 {
                     ChkAttachedStatic.Checked = false;

                 }
                 NotSaleItem.Text = dt.Tables[0].Rows[0]["NotSaleItem"].ToString();
                 CmpMail.Text = dt.Tables[0].Rows[0]["MailConcept"].ToString();
                }
            }
            if (TabControl.SelectedTab == payroll)
            {
                Flexgridclassic.Rows = 1;
                DataSet dt = new DataSet();
                dt = BL.PayRollsettingscreen("selectHd","","");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {

                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["HRMS"]) == 1)
                    {
                        CheckHr.Checked = true;
                    }
                    else
                    {
                        CheckHr.Checked = false;
                    }


                    if (Convert.ToInt32(dt.Tables[0].Rows[0]["HR"]) == 1)
                    {
                        checkSp.Checked = true;
                    }
                    else
                    {
                        checkSp.Checked = false;

                    }
                    
                   
                }
            }

        }
        private void InsertTableStores(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            if (CmbGateinward.Text == "Yes")
            {
                MdlAuto.Gateinward = 1;
            }
            else
            {
                MdlAuto.Gateinward = 0;
            }

            string DcCheck = ChkDcCheck.Checked == true ? "1" : "0";
            string FlowLocation = ChkLocation.Checked == true ? "1" : "0";

            //string DcCheck = "";
            //if (ChkDcCheck.Checked == true)
            //{
            //    DcCheck = "1";
            //}
            //else
            //{
            //    DcCheck = "0";
            //}

            DtInsert = BL.Storessettingscreen(FlagType, TxtTolerancePer.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), CmbGateinward.Text, CmpTrayApplicable.Text,
                DcCheck, cmbGateinwardItemdetails.Text, FlowLocation, CmbSCDCScItemS.Text, CmbMatIssSC.Text, CmpSubAssmlyIssue.Text, CmbFinalProductIssue.Text, CmbDeviation.Text, CmbGateReworkColorCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void ChangeRecordStores(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTableStores(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTableStores(StrFlagtype);
            }
        }
        private void BtnStoresSave_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordStores(StrAction);
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnStoresCancel_Click(object sender, EventArgs e)
        {
            TxtTolerancePer.Clear();

        }

        private void TxtTolerancePer_TextChanged(object sender, EventArgs e)
        {
            if (TxtTolerancePer.Text != "")
            {
                SW.SWPercentChk(Convert.ToDouble(TxtTolerancePer.Text));

            }

        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
        }

        private void InsertTableSales(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            if (CmbGateinward.Text == "Yes")
            {
                MdlAuto.Gateinward = 1;
            }
            else
            {
                MdlAuto.Gateinward = 0;
            }
            int Flag = 0;
            if (ChkMapping.Checked == true)
            {
                Flag = 1;
            }
            else
            {
                Flag = 0;
            }

            int ScheduleInvoice = 0;
            if (ChkInvoice.Checked == true)
            {
                ScheduleInvoice = 1;
            }
            else
            {
                ScheduleInvoice = 0;
            }
            int ScheduleRate = 0;
            if (ChckMultiRate.Checked == true)
            {
                ScheduleRate = 1;
            }
            else
            {
                ScheduleRate = 0;
            }

            int AutoFlag = 0;
            if (ChkAutoReview.Checked == true)
            {
                AutoFlag = 1;
            }
            else
            {
                AutoFlag = 0;
            }
            int AttchDoc = 0;
            if (ChkAttachedStatic.Checked == true)
            {
                AttchDoc = 1;
            }
            else
            {
                AttchDoc = 0;
            }
            //string Flag = ChkMapping.Checked == true ? "1" : "0";
            //string ScheduleInvoice = ChkInvoice.Checked == true ? "1" : "0";

            DtInsert = BL.Salessettingscreen(FlagType, CmpPoLineNo.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), CmbAcc.Text, Flag, ScheduleInvoice,
                ScheduleRate, AutoFlag, AttchDoc, CmbProjectFlowPRocessRev.Text, CmbCurrencyValue.Text, CmbEQSame.Text, CmbQuotSrep.Text, NotSaleItem.Text, CmpMail.Text,
                CmbTentativeSchCust.Text, cmpTCSCalculation.Text,CmbDespatchFailure.Text,CmbExportStockCheck.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void ChangeRecordSales(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTableSales(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTableSales(StrFlagtype);
            }
        }
        private void BtnSales_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordSales(StrAction);
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnSalesCancel_Click(object sender, EventArgs e)
        {
            CmpPoLineNo.SelectedIndex = -1;
        }

        private void ChkSupplierAuto_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkSupplierAuto.Checked == true)
            //{
            //    ChkSupplierF1.Checked = false;
            //}
           
        }

        private void ChkSupplierF1_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkSupplierF1.Checked == true)
            //{
            //    ChkSupplierAuto.Checked = false;
            //}
           
        }

        private void ChkScAuto_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkScAuto.Checked == true)
            //{
            //    ChkScF1.Checked = false;
            //}
        }

        private void ChkScF1_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkScF1.Checked == true)
            //{
            //    ChkScAuto.Checked = false;
            //}
        }

        private void Sales_Click(object sender, EventArgs e)
        {

        }

        private void FlexGridOperation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlexGridOperation.ColSel == 1)
                {
                    Callsearch("Ope");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGridOperation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = FlexGridOperation.Row;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlexGridOperation, FlexGridOperation.Cols, 13);
                    SW.SWRowHeaderNoComp(FlexGridOperation);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (FlexGridOperation.ColSel == 1)
                    {
                        Callsearch("Ope");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                        FrmV.Show(this);
                    }
                 
                }
                else if (e.KeyCode == Keys.F2)
                {
                    string MatCode = Convert.ToString(FlexGridOperation[SelectedRow, 1]);
                    SW.C1RowDelete(FlexGridOperation);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    if (Convert.ToString(FlexGridOperation[SelectedRow, 1]) != "")
                    {
                        SW.C1RowInsert(FlexGridOperation);
                    }
                }
                SW.SWRowHeaderNocomp(FlexGridOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGridOperation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlexGridOperation.ColSel == 1)
                    {
                        Callsearch("Ope");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceSetting");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbGateinward_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbGateinward.Text == "YES")
            {
                cmbGateinwardItemdetails.Visible = true;
                label45.Visible = true;
            }
            else
            {
                cmbGateinwardItemdetails.Text = "NO";
                cmbGateinwardItemdetails.Visible = false ;
                label45.Visible = false ;
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void label28_Click(object sender, EventArgs e)
        {

        }

        private void Production_Click(object sender, EventArgs e)
        {

        }

        private void BtnPaySave_Click(object sender, EventArgs e)
        {
            try
            
            {

                if (BtnPaySave.Text == "&Save")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecordPayroll(StrAction);
                }
            }


            
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
            
        }

        public void ChangeRecordPayroll(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTablePayRoll(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTablePayRoll(StrFlagtype);
            }
        }
        private void InsertTablePayRoll(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            int FlagHr = 0;
            int FlagSp = 0;
      
   
            if (CheckHr.Checked == true)
            {
                FlagHr = 1;
            }
            else
            {
                FlagHr = 0;
            }
             if (checkSp.Checked == true)
            {
                FlagSp = 1;
            }
            else
            {
                FlagSp = 0;
            }
            
          
            DtInsert = BL.Payrollsettingscreen(SWOT_MFG.MdlAuto.StrUserName, FlagHr, FlagSp ,FlagType);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWCntrlsClear(this);

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnPayCancel_Click(object sender, EventArgs e)
        {
            CheckHr.Checked = false;
            checkSp.Checked = false;

        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void label73_Click(object sender, EventArgs e)
        {

        }

        private void CmbDespatchFailure_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
        

    }
}
        
    

