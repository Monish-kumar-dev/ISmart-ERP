using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient ;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmMaintanenceItem : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        String Path1;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int IncNo = 0;
        int IncNo1 = 0;
        private string MaintenCategory = "";
        public FrmMaintanenceItem()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MainType":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MainTypeMaster1", "MainType", "", "", "", "", "", "", "", "", "");
                    break;
                case "SameItem":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "SAMEITEMMASTER", "SameItem", "", "", "", "", "", "", "", "", "");
                    break;
              
                case "Item":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMMASTER", "Item", "", "", "", "", "", "", "", "", "");
                    break;
                case "Department":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "DepartmentMaster", "Department", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MainType":
                   
                    TxtSMainCode.Text = FrmViewNew.listvar ;
                
                    break;
                case "SameItem":
                      txtitemcode.Text = FrmViewNew.listvar ;
                    txtitemname.Text = FrmViewNew.ListSubVar ;
                 
                    break;
                case "Item":
                    txtitemcode.Text = FrmViewNew.ListSubVar;
                    txtitemname.Text = FrmViewNew.ListSubVar1 ;
                 
                    break;
                case "Department":
                   txtRespDept .Text = FrmViewNew.listvar ;
                   
                    break;
               
               
            }
        }

        public void textvalidate()
        {
            if (cmbmaintaintype.Text == "General")
            {
                if (txtRespDept.Text == "")
                {
                    MessageBox.Show("Department  is Must");
                    txtRespDept.Focus();
                }
                //else if (txtwarrentyfrom.Text == "")
                //{
                //    MessageBox.Show("Warrenty from date is Must");
                //    return;
                //}
                //else if (txttowarrentyto1.Text == "")
                //{
                //    MessageBox.Show("Warrenty To date is Must");
                //    return;
                //}
                else if (chkAmc.Checked == true && txtAmcprovider .Text == ""  )

                {
                   
                    MessageBox.Show("Amc Details is Must");
                    return;
                }
                else if (txtAMCfrom.Text == ""  && chkAmc.Checked == true)
                {
                    MessageBox.Show("Amc from  date is must");
                    return;
                }
                else if ( txttoamc.Text == "" && chkAmc.Checked == true)
                {
                    MessageBox.Show("Amc To  date is must");
                    return;

                }
                else if (chkInsurance.Checked == true && txtInsuranceprovider .Text == "" )
                {
                    MessageBox.Show("Insurance Details is Must");
                    return;
                }

                else if (txtinsurancefrom .Text == "" && chkInsurance.Checked == true)
                {
                    MessageBox.Show("Insurance from  date is must");
                    return;
                }
                else if ( txtinsuranceTo.Text == "" && chkInsurance.Checked == true)
                {
                    MessageBox.Show("Insurance To  date is must");
                    return;
                }

                else
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }

            }
            else if (cmbmaintaintype.Text == "Item")
            {
                if (txtcompanyrefno.Text == "")
                {
                    MessageBox.Show("Company Ref No is Must");
                }
                else if (txtserialno.Text == "")
                {
                    MessageBox.Show("Serial No is Must");
                }
                else if (txtRespDept .Text == "")
                {
                    MessageBox.Show("Department  is Must");
                }
                else if (chkAmc.Checked == true && txtAmcprovider.Text == "")
                {

                    MessageBox.Show("Amc Details is Must");
                    return;
                }
                else if (txtAMCfrom.Text == "" && chkAmc.Checked == true)
                {
                    MessageBox.Show("Amc from  date is must");
                    return;
                }
                else if (txttoamc.Text == "" && chkAmc.Checked == true)
                {
                    MessageBox.Show("Amc To  date is must");
                    return;

                }
                else if (chkInsurance.Checked == true && txtInsuranceprovider.Text == "")
                {
                    MessageBox.Show("Insurance Details is Must");
                    return;
                }

                else if (txtinsurancefrom.Text == "" && chkInsurance.Checked == true)
                {
                    MessageBox.Show("Insurance from  date is must");
                    return;
                }
                else if (txtinsuranceTo.Text == "" && chkInsurance.Checked == true)
                {
                    MessageBox.Show("Insurance To  date is must");
                    return;
                }
                else
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                   
                    if (SW.ValidateForm(this))
                    {
                       
                        textvalidate();
                        
                            //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //{
                            //    ChangeRecord(StrAction);
                            //}
                        label32.Visible = false;
                        cmbstatus.Visible = false;
                        CmbCriticalMachine.Text = "";
                       
                    }
                }
                else
                {
                    StrAction = "Update";
                  
                    {
                        textvalidate();                     
                           
                        label32.Visible = false;
                        cmbstatus.Visible = false;
                        cmbmaintaintype.Enabled = true ;
                        txtgenitemcode.Enabled = true;
                        txtitemcode.Enabled = true;
                        txtitemname.Enabled = true;
                        TxtMainCode.Enabled = true;
                    }
                    //}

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


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertMaintence(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertMaintence(StrFlagtype);
            }
        }

        private void InsertMaintence(String FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
                  
            if (StrAction == "Save")
            {
                if (checkBox1.Checked == true)
                {
                    if (SW.ChkRepeatData("Tbl_MaintainMachineHd", "MainItemCode", TxtMainCode.Text) == false)
                    {
                        TxtMainCode.Text = "";
                        return;
                    }
                }
               
                AutoMainCode();
                
            }
            
            else if (StrAction == "Update")
            {
                IncNo = Convert.ToInt32(TxtMainCode.Text.Substring(3, 3));
            }
            

            if (cmbmaintaintype.Text == "General")
            {
              
                dt = BL.InsertMainTypeItem(TxtMainCode.Text, txtgenitemcode.Text,txtitemname.Text ,
                txtMake.Text, txtCapcity.Text, txtModel.Text, txtmanufacturedate .Text, txtusermanual.Text, txtservicefrequency.Text,
                cmbservicefre.Text, txtwarrentyfrom .Text ,txttowarrentyto1 .Text,txtAmcprovider .Text ,txtAMCfrom .Text ,txttoamc .Text ,
                txtInsuranceprovider .Text ,txtinsurancefrom .Text ,txtinsuranceTo .Text , Convert.ToString(IncNo),
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), 
                FlagType, cmbmaintaintype.Text, txtcompanyrefno.Text, txtserialno.Text,txtRespDept.Text, txtitemloca.Text, txtspecification.Text,
                txtRemarks.Text,cmbstatus.Text,Convert.ToString(IncNo1),txtInstallationdate.Text,txtdateofpurchase .Text ,txtdiagramno.Text ,txtcostofmachine.Text ,txtpowerreq .Text,CmbCriticalMachine.Text    );
            }
            else if (cmbmaintaintype.Text == "Item")
            {
                    dt = BL.InsertMainTypeItem(TxtMainCode.Text, txtitemcode.Text, txtitemname.Text,
                    txtMake.Text, txtCapcity.Text, txtModel.Text, txtmanufacturedate.Text, txtusermanual.Text, txtservicefrequency.Text,
                    cmbservicefre.Text, txtwarrentyfrom.Text, txttowarrentyto1.Text, txtAmcprovider.Text, txtAMCfrom.Text, txttoamc.Text,
                    txtInsuranceprovider.Text, txtinsurancefrom.Text, txtinsuranceTo.Text, Convert.ToString(IncNo),
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    FlagType, cmbmaintaintype.Text, txtcompanyrefno.Text, txtserialno.Text, txtRespDept.Text, txtitemloca.Text,
                    txtspecification.Text, txtRemarks.Text, cmbstatus.Text, Convert.ToString(0), txtInstallationdate.Text, txtdateofpurchase.Text, txtdiagramno.Text, txtcostofmachine.Text, txtpowerreq.Text, CmbCriticalMachine.Text);
            }
           

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                txtmanufacturedate.Clear();
                CmbCriticalMachine.Text = "";
                cleartboxes();
                // SW.SetFunctionalrights("Maintenance", "Maintenance Item");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Fill");
                txtitemname .Focus();
            }
            else if (StrErrorResult.Contains("Violation of PRIMARY KEY constraint PK_Tbl_Main_DOBC837B7C2624A9"))
            {
                MessageBox.Show("Maintenance Code Already Exist", SW.strCompanyName);
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void cleartboxes()
        {
            txtMake.Clear();
            txtModel.Clear();
            txtRespDept.Clear();
            txtcompanyrefno.Clear();
            txtInsuranceprovider.Clear();
            txtCapcity.Clear();
            txtserialno.Clear();
            txtusermanual.Clear();
            txtservicefrequency.Clear();
            cmbservicefre.Text = "";
            txtitemloca.Clear();
            txtmanufacturedate.Clear();
            txtspecification.Clear();
            txtRemarks.Clear();
            txtinsurancefrom.Clear();
            txtinsuranceTo.Clear();
            txtAMCfrom.Clear();
            txtAmcprovider.Clear();
            txttoamc.Clear();
            txttowarrentyto1.Clear();
            txtwarrentyfrom.Clear();
            chkAmc.Checked = false;
            chkInsurance.Checked = false;
        }

        private void AutoMainCode()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //IncNo = SW.SWGetMaxCode("Tbl_MainType", "IncNo", "", "", "", "");   
             
                if (cmbmaintaintype.Text == "General")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_MaintainMachineHd", "IncNo", "", "", "", "");
                    IncNo1 = SW.SWGetMaxCode("Tbl_MaintainMachineHd", "IncNo1", "", "MaintainType", cmbmaintaintype.Text, "");

                   
                    
                    TxtMainCode.Text = "MIC" + Convert.ToString(string.Format("{0:D3}", IncNo));
                    txtgenitemcode.Text = "GN" + Convert.ToString(string.Format("{0:D3}", IncNo1));
                }
                else if (cmbmaintaintype.Text == "Item")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_MaintainMachineHd", "IncNo", "", "", "", "");

                    TxtMainCode.Text = "MIC" + Convert.ToString(string.Format("{0:D3}", IncNo));
                   // TxtMainCode.Text = "MCI" + Convert.ToString(string.Format("{0:D3}", IncNo));
                   
                }
            }
        }


        //private void AutoItemCode()
        //{
        //    if (cmbmaintaintype.Text == "General")
        //    {
        //        IncNo = SW.SWGetMaxCode("Tbl_MaintainMachineHd", "IncNo", "", "", "", "");
        //        txtgenitemcode.Text = "GN" + Convert.ToString(string.Format("{0:D3}", IncNo));
        //    }
        //}
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMainType("Show", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }
        }
        private void FillGrid(string Event)
        {
            con = SW.SwotConnection();
            con.Open();
            GrdMainType.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectMainTypeItem("Fill", "", "", "");
           

            FillData(dt);
        }
        private void FillData(DataTable dt)
        {
            GrdMainType.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMainType.Rows.Add();
                    GrdMainType[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdMainType[i + 1, 1] = dt.Rows[i]["MainItemCode"].ToString();
                    GrdMainType[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    GrdMainType[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    GrdMainType[i + 1, 4] = dt.Rows[i]["MaintainType"].ToString();

                }
            }
        }
        private void FrmMaintanenceItem_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Maintenance Item");
            StrAction = "Save";
            cmbmaintaintype.Text = "General";
            
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    AutoItemCode();
            //}
            Path1 = Path.GetDirectoryName(Application.ExecutablePath);
            Directory.CreateDirectory(@"" + Path1+ "\\Maintainencefiles");
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
           // FillGrid("Show");
            FillGrid("Fill");
            CmbPageSize.SelectedIndex = 0;
            txtitemcode .Focus();
            Autocomplete();
            cmbstatus.Text = "Active";
            if (GrdMainType.Rows.Count > 1)
            {
                FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                FillGrid("Fill");
                txtitemcode.Focus();
            }
            else
            {
                FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                FillGrid("Fill");
                txtitemcode.Focus();
            }
            new FormBorderizer(this.Controls);
            txtitemcode .Focus();

        }

        private void txtitemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbmaintaintype.Text == "Item" && checkBox1.Checked == true)
                {
                    Callsearch("SameItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtitemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (cmbmaintaintype.Text == "Item" && checkBox1.Checked == true)
                    {
                        Callsearch("SameItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
           if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (cmbmaintaintype.Text == "Item" && checkBox1.Checked == true)
                    {
                        Callsearch("SameItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }
        public void DispalyHdtable(string MainCode)
        {
            DataTable ds = new DataTable();
            dt = BL.SelectMainTypeItem ("SelectHd", MainCode, "", "");
            cmbmaintaintype.Text = dt.Rows[0]["MaintainType"].ToString();
            txtitemcode.Text = dt.Rows[0]["ItemCode"].ToString();
            //txtitemname.Text = SW.SWGet_Name ("MachineName","Tbl_MachineHd","MachineCode",dt.Rows[0]["ItemCode"].ToString());
            txtitemname.Text =  dt.Rows[0]["ItemName"].ToString();
            txtMake.Text = dt.Rows[0]["Make"].ToString();
            txtModel.Text = dt.Rows[0]["Model"].ToString();
            txtCapcity.Text = dt.Rows[0]["Capacity"].ToString();
            txtusermanual.Text = dt.Rows[0]["UserManual"].ToString();
            txtservicefrequency.Text = dt.Rows[0]["ServiceFrequency"].ToString();
            cmbservicefre.Text = dt.Rows[0]["frequencydues"].ToString();
            txtmanufacturedate.Text=Convert.ToDateTime(dt.Rows[0]["Manufactureddate"]).ToString("dd/MM/yyyy");
            if (txtmanufacturedate.Text == "01/01/1900")
            {
                txtmanufacturedate.Text = "";
            }
            txtwarrentyfrom.Text = Convert.ToDateTime(dt.Rows[0]["fromWarrenty"]).ToString("dd/MM/yyyy");
            if (txtwarrentyfrom.Text == "01/01/1900")
            {
                txtwarrentyfrom.Text = "";
            }
            txttowarrentyto1.Text = Convert.ToDateTime(dt.Rows[0]["ToWarrenty"]).ToString("dd/MM/yyyy");
            if (txttowarrentyto1.Text == "01/01/1900")
            {
                txttowarrentyto1.Text = "";
            }
            txtAmcprovider.Text = dt.Rows[0]["AMCProviderName"].ToString();
            txtAMCfrom.Text = Convert.ToDateTime(dt.Rows[0]["fromAmc"]).ToString("dd/MM/yyyy");
            if (txtAMCfrom.Text == "01/01/1900")
            {
                txtAMCfrom.Text = "";
            }
            txttoamc.Text = Convert.ToDateTime(dt.Rows[0]["ToAMC"]).ToString("dd/MM/yyyy");
            if (txttoamc.Text == "01/01/1900")
            {
                txttoamc.Text = "";
            }
            txtInsuranceprovider.Text = dt.Rows[0]["InsuranceProviderName"].ToString();

            txtinsurancefrom.Text = Convert.ToDateTime(dt.Rows[0]["fromInsurance"]).ToString("dd/MM/yyyy");
            if (txtinsurancefrom.Text == "01/01/1900")
            {
                txtinsurancefrom.Text = "";
            }
            txtinsuranceTo.Text = Convert.ToDateTime(dt.Rows[0]["ToInsurance"]).ToString("dd/MM/yyyy");
            if (txtinsuranceTo.Text == "01/01/1900")
            {
                txtinsuranceTo.Text = "";
            }
            txtspecification.Text = dt.Rows[0]["Specifications"].ToString();
            txtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
            txtcompanyrefno.Text = dt.Rows[0]["CompanyReferenceNo"].ToString();
            txtgenitemcode.Text = dt.Rows[0]["Itemcode"].ToString(); 
            cmbstatus.Text = dt.Rows[0]["Status"].ToString();
            txtserialno.Text = dt.Rows[0]["SerialNo"].ToString();
            txtRespDept.Text = dt.Rows[0]["DeptName"].ToString();
            txtitemloca.Text = dt.Rows[0]["Itemlocation"].ToString();
            txtInstallationdate.Text = Convert.ToDateTime(dt.Rows[0]["Installationdate"]).ToString("dd/MM/yyyy");
            if (txtInstallationdate.Text == "01/01/1900")
            {
                txtInstallationdate.Text = "";
            }
            txtdateofpurchase.Text = Convert.ToDateTime(dt.Rows[0]["DateofPurchase"]).ToString("dd/MM/yyyy");
            if (txtdateofpurchase.Text == "01/01/1900")
            {
                txtdateofpurchase.Text = "";
            }
            txtdiagramno.Text = dt.Rows[0]["DiagramNo"].ToString();
            txtpowerreq.Text = dt.Rows[0]["PowerRequirement"].ToString();
            txtcostofmachine.Text = dt.Rows[0]["CostofMachine"].ToString();
            CmbCriticalMachine.Text = dt.Rows[0]["CriticalType"].ToString();
      
        }
        private void GrdMainType_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedRow = GrdMainType.Row;
            if (GrdMainType.MouseRow > 0)
            {
                if (selectedRow >= 1)
                {
                    if (GrdMainType.ColSel == 5)
                    {
                        SW.SetFunctionalrights("Maintenance", "Maintenance Item");
                        //StrAction = "Update";
                        //SW.SWFormButtonStatus(this, "Update");
                        if (SW.ChkReverseData("This Maintenance Item Code", "Tbl_MainTypeDt", "MainItemCode", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "") == false)
                        {
                            BtnSubmit.Enabled = false;
                        }
                        cmbmaintaintype.Enabled = false;
                        txtgenitemcode.Enabled = false;
                        txtitemcode.Enabled = false;
                        txtitemname.Enabled = false;
                        TxtMainCode.Enabled = false;
                        DispalyHdtable( Convert.ToString(GrdMainType[selectedRow, 1]));
                        label32.Visible = true;
                        cmbstatus.Visible = true;
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtMainCode.ReadOnly = true;
                        TxtMainCode.Text = Convert.ToString(GrdMainType[selectedRow, 1]);
                        TabMainCategory.SelectedTab = Add;
                        //SW.SWFormButtonStatus(this, "Update");                            
                    }
                    else if (GrdMainType.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Maintenance", "Maintenance Item");
                        if (SW.ChkReverseData("This MainItemCode", "Tbl_MainTypeDt", "MainItemCode", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "CheckList Mapping"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String DMainCode = Convert.ToString(GrdMainType[selectedRow, 1]);
                                string Temp = SW.SWGet_Name("MainItemCode", "Tbl_MaintainMachineHd", "MainItemCode", DMainCode);
                                if (DMainCode == Temp)
                                {
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectMainTypeItem ("Delete", Convert.ToString(GrdMainType[selectedRow, 1]), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);

                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");

                                        if (GrdMainType.Rows.Count > 1)
                                        {
                                            FillGrid("Show");
                                            CmbPageSize.SelectedIndex = 0;
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = false;
                                            FillGrid("Fill");
                                        }
                                        else
                                        {
                                            FillGrid("Show");
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;
                                            BtnFirst.Visible = false;
                                            BtnLast.Visible = false;
                                            BtnPrevious.Visible = false;
                                            BtnNext.Visible = false;
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;
                                            FillGrid("Fill");
                                        }
                                    }

                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    FillGrid("Show");
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                    FillGrid("Fill");
                                }
                            }

                        }

                    }
                }
            }

            GrdMainType.Col = 1;
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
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

        private void textBox1_Validated(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void button6_Click(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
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
                    TxtPageNo.Text = "1";
                }
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("Show");
            FillGrid("Fill");
            textBox1_Validated("", e);
        }

        private void TxtSMainCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MainType");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
            FrmV.ShowDialog(this);
            
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMainTypeItem("SelectAll", "", "", "");
                FillData(dt);
             }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                
                dt = BL.SelectMainTypeItem("Select", TxtSMainCode .Text , "", "");
                FillData(dt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void TxtSMainCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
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

        private void TxtSMainCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            cmbmaintaintype.Enabled = true ;
            txtgenitemcode.Enabled = true;
            txtitemcode.Enabled = true;
            txtitemname.Enabled = true;
            TxtMainCode.Enabled = true;
            cmbstatus.Text = "Active";
            CmbCriticalMachine.Text = "";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                txtmanufacturedate.Clear();
                SW.SWCntrlsClear(this);
                label32.Visible = false ;
                cmbstatus.Visible = false;
                cleartboxes();
                StrAction = "Save";
            }
           
        }
        public void clear()
        {
            TxtMainCode.Text = "";
            //txtmainitemname.Text = "";
            txtgenitemcode.Text = "";
            txtitemcode.Text = "";
            txtitemname.Text = "";
            CmbCriticalMachine.Text = "";
        }

        private void cmbmaintaintype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbmaintaintype.Text == "General")
            {
                lblmaintaincode.Visible = true;
                TxtMainCode.Visible = true;
                //txtmainitemname.Visible = true;

                lblmaintainitem.Visible = false;
                txtitemcode.Visible = false;
                txtitemname.Visible = true ;
                checkBox1.Visible  = false;
                
                clear();
            }
            else if (cmbmaintaintype.Text == "Item")
            {
                lblmaintaincode.Visible = false;
                TxtMainCode.Visible = false;
                txtgenitemcode.Visible = false;
                lblmaintainitem.Visible = true;
                txtitemcode.Visible = true;
                txtitemname.Visible = true;
                checkBox1.Visible = true;
                checkBox1.Checked = false;

                clear();
            }
            else
            {
                MessageBox.Show("Selection of MaintainenceType is Must");
            }
        }


        private void Autocomplete()
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectMainTypeItem("SelectAutoFill", txtitemname.Text, "", "");
            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(txtitemname, dt1);
            }
        }

        private void checkBox1_Click(object sender, EventArgs e)
        {
           
        }

       

        private void button1_Click(object sender, EventArgs e)
        {
            //openFileDialog1.Filter = " Files|*.pdf";
            openFileDialog1.Filter = "All Files|*.doc; *.xls; *.pdf"; // In the filter you should write all the types of image 
            //that you would like to open separete by |, example: "Png Images| *.png"  
            openFileDialog1.ShowDialog(); // This show the dialog 
            String FileExtension = System.IO.Path.GetExtension(openFileDialog1.FileName);
            //if ()
            //{
            //    Directory.CreateDirectory(@"" + txtusermanual.Text + "\\Maintainencefiles\\" + com + "\\pdf");
            //}
            //String newfile = Path.GetDirectoryName(Application.ExecutablePath) + "\\Maintainencefiles\\" + FileExtension;
            //Directory.CreateDirectory(@"" + Path.GetDirectoryName(Application.ExecutablePath) + "\\Maintainencefiles");
            String newfile = Path.GetDirectoryName(Application.ExecutablePath) + "\\Maintainencefiles\\"+txtusermanual.Text+ FileExtension ;
           if (openFileDialog1.FileName.ToString() != "") // we check that theres a file selected. 
            {
               String com = openFileDialog1.FileName.ToString();
              // txtusermanual.Text = System.IO.Directory.GetCurrentDirectory();
               //txtusermanual.Text = com;
                File.Copy(com, newfile,true );
               // Directory.CreateDirectory(@"" + txtusermanual.Text + "\\Maintainencefiles\\" + com + "\\pdf");
              }
        }

        private void chkAmc_Click(object sender, EventArgs e)
        {
            if (chkAmc.Checked == true)
            {
                label13.Visible = true;
                txtAmcprovider.Visible = true;
                label27.Visible = true;
                txtAMCfrom.Visible = true;
                txttoamc.Visible = true;
                dtfromAmc.Visible = true;
                dtToAMC.Visible = true;
            }
            else
            {
                label13.Visible = false;
                txtAmcprovider.Visible = false;
                label27.Visible = false;
                txtAMCfrom.Visible = false;
                txttoamc.Visible = false;
                dtfromAmc.Visible = false;
                dtToAMC.Visible = false;

            }
        }

        private void chkInsurance_Click(object sender, EventArgs e)
        {
            if (chkInsurance.Checked == true)
            {
                label14.Visible = true;
                label31.Visible = true;
                txtInsuranceprovider.Visible = true;
                txtinsurancefrom.Visible = true;
                txtinsuranceTo.Visible = true;
                dtToInsurance.Visible = true;
                dtfrominsurance.Visible = true;
            }
            else
            {
                label14.Visible = false;
                label31.Visible = false;
                txtInsuranceprovider.Visible = false;
                txtinsurancefrom.Visible = false;
                txtinsuranceTo.Visible = false;
                dtToInsurance.Visible = false;
                dtfrominsurance.Visible = false;

            }

        }

       

        private void dtfromwarrenty_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtwarrentyfrom .Text != "")
                {
                    if (txttowarrentyto1  .Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txttowarrentyto1.Text), Convert.ToDateTime(txtwarrentyfrom.Text), "To Date") == false)
                        {
                            txtwarrentyfrom.Text = "";
                            txtwarrentyfrom.Focus();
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

        private void dtfromwarrenty_ValueChanged(object sender, EventArgs e)
        {
            txtwarrentyfrom.Text = Convert.ToDateTime(dtfromwarrenty.Text).ToString("dd/MM/yyyy");
        }

        private void dtTowarrenty_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txttowarrentyto1 .Text != "")
                {
                    if (txtwarrentyfrom .Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtwarrentyfrom.Text), Convert.ToDateTime(txttowarrentyto1.Text), "From Date") == false)
                        {
                            txttowarrentyto1.Text = "";
                            txttowarrentyto1.Focus();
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

        private void dtTowarrenty_ValueChanged(object sender, EventArgs e)
        {
            txttowarrentyto1.Text = Convert.ToDateTime(dtTowarrenty.Text).ToString("dd/MM/yyyy");
        }

        private void dtfromAmc_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtAMCfrom .Text != "")
                {
                    if (txttoamc .Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txttoamc.Text), Convert.ToDateTime(txtAMCfrom.Text), "To Date") == false)
                        {
                            txtAMCfrom.Text = "";
                            txtAMCfrom.Focus();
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

        private void dtfromAmc_ValueChanged(object sender, EventArgs e)
        {
            txtAMCfrom.Text = Convert.ToDateTime(dtfromAmc.Text).ToString("dd/MM/yyyy");
        }

        private void dtToAMC_ValueChanged(object sender, EventArgs e)
        {
            txttoamc.Text = Convert.ToDateTime(dtToAMC.Text).ToString("dd/MM/yyyy");
        }

        private void dtfrominsurance_ValueChanged(object sender, EventArgs e)
        {
            txtinsurancefrom.Text = Convert.ToDateTime(dtfrominsurance.Text).ToString("dd/MM/yyyy");
        }

        private void dtToInsurance_ValueChanged(object sender, EventArgs e)
        {
            txtinsuranceTo.Text = Convert.ToDateTime(dtToInsurance.Text).ToString("dd/MM/yyyy");
        }

        private void txtcompanyrefno_Leave(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMainTypeItem("Selectcmpref", txtcompanyrefno.Text, "", "");
            //if (dt.Rows.Count > 0 && dt.Rows[0]["CompanyReferenceNo"].ToString() != "")
            //{
            //    txtcompanyrefno.Clear();
            //    MessageBox.Show("This CompanyRefno already exists");
            //}
            //else
            //{
            //    MessageBox.Show("Pl enter CompanyRefNo");
            //}
        }

        private void txtserialno_Leave(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMainTypeItem("Selectserialno", txtserialno.Text, "", "");
            //if (dt.Rows.Count > 0 && dt.Rows[0]["SerialNo"].ToString() != "")
            //{
            //    txtserialno.Clear();
            //    MessageBox.Show("This SerialNo already exists");
            //}
            //else
            //{
            //    MessageBox.Show("Pl enter SerialNo");
            //}
        }

        private void txtcompanyrefno_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtserialno_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtRespDept_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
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

        private void txtitemloca_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtRespDept_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtRespDept_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintanenceItem");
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            txtmanufacturedate.Text = DTP1.Text;
            if (DateTime.Parse(txtdateofpurchase.Text) <= DateTime.Parse(txtmanufacturedate.Text))
            {
                MessageBox.Show("Manufacture date should be less than  date of purchase");
                txtmanufacturedate.Clear();
            }
            else
            {
                txtmanufacturedate.Text = DTP1.Text;
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {

        }

        private void dtToAMC_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txttoamc .Text != "")
                {
                    if (txtAMCfrom .Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtAMCfrom.Text), Convert.ToDateTime(txttoamc.Text), "From Date") == false)
                        {
                            txttoamc.Text = "";
                            txttoamc.Focus();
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

        private void dtfrominsurance_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtinsurancefrom .Text != "")
                {
                    if (txtinsuranceTo .Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtinsuranceTo.Text), Convert.ToDateTime(txtinsurancefrom.Text), "To Date") == false)
                        {
                            txtinsurancefrom.Text = "";
                            txtinsurancefrom.Focus();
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

        private void dtToInsurance_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtinsurancefrom .Text != "")
                {
                    if (txtinsuranceTo .Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtinsurancefrom.Text), Convert.ToDateTime(txtinsuranceTo.Text), "From Date") == false)
                        {
                            txtinsuranceTo.Text = "";
                            txtinsuranceTo.Focus();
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

        private void chkAmc_CheckedChanged(object sender, EventArgs e)
        {
            if (chkAmc.Checked == true)
            {
                label13.Visible = true;
                txtAmcprovider.Visible = true;
                label27.Visible = true;
                txtAMCfrom.Visible = true;
                txttoamc.Visible = true;
                dtfromAmc.Visible = true;
                dtToAMC.Visible = true;

            }
            else
            {
                label13.Visible = false;
                txtAmcprovider.Visible = false;
                label27.Visible = false;
                txtAMCfrom.Visible = false;
                txttoamc.Visible = false;
                dtfromAmc.Visible = false;
                dtToAMC.Visible = false;

            }
        }

        private void chkInsurance_CheckedChanged(object sender, EventArgs e)
        {
            if (chkInsurance.Checked == true)
            {
                label14.Visible = true;
                label31.Visible = true;
                txtInsuranceprovider.Visible = true;
                txtinsurancefrom.Visible = true;
                txtinsuranceTo.Visible = true;
                dtToInsurance.Visible = true;
                dtfrominsurance.Visible = true;
            }
            else
            {
                label14.Visible = false;
                label31.Visible = false;
                txtInsuranceprovider.Visible = false;
                txtinsurancefrom.Visible = false;
                txtinsuranceTo.Visible = false;
                dtToInsurance.Visible = false;
                dtfrominsurance.Visible = false;

            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            txtInstallationdate.Text = dateTimePicker1.Text;
            if (DateTime.Parse(txtInstallationdate.Text) < DateTime.Parse(txtdateofpurchase.Text))
            {
                MessageBox.Show("Installation Date Should not be less than Date of Purchase");
                txtInstallationdate.Clear();
            }
            else
            {

                txtInstallationdate.Text = dateTimePicker1.Text;
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            txtdateofpurchase.Text = dateTimePicker2.Text;
        }

             
    }
}
