using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmTaxMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;


        int flag1 = 0, flag2 = 0, flag3 = 0, flag4 = 0, flag5 = 0, flag6 = 0, flag7 = 0;
        
        public FrmTaxMaster()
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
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
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        CodeGen();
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

        private void InsertTable(string FlagType)
        {



            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtTax.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TaxCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Applicable", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            for (int i = 0; i < GrdLocation.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TaxCode"] = Convert.ToString(com);
                DRow["LocationCode"] = Convert.ToString(GrdLocation.Rows[i].Cells[0].Value);
                DRow["LocationName"] = Convert.ToString(GrdLocation.Rows[i].Cells[1].Value);

                string ApplicableVal = "0";

                if (Convert.ToBoolean(GrdLocation.Rows[i].Cells[2].Value)==true)
                {
                    ApplicableVal="1";
                }
                else
                {
                    ApplicableVal="0";
                }

                DRow["Applicable"] = ApplicableVal;
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }





                string ChkYesVal="0",ChkPurVal="0",ChkNoVAl="0",ChkSalesVAl="0",TCSRevision="0";
            
                if(chkNo.Checked==true)
                {
                ChkNoVAl="1";
                }

                if(chkSales.Checked==true)
                {
                ChkSalesVAl="1";
                }

                if(ChkYes.Checked==true)
                {
                ChkYesVal="1";
                }
                if(chkPurchase.Checked==true)
                {
                ChkPurVal="1";
                }

                if (ChkRevisionTCS.Checked == true)
                {
                    TCSRevision = "1";
                }




                string IncNo2 = TxtTax.Text.Substring(1, 5); 

            dt = BL.TaxMaster(TxtLocationCode.Text,CobGroup.Text,TxtTax.Text,TxtPer.Text,TxtDes.Text,ChkYesVal,ChkNoVAl,ChkPurVal,ChkSalesVAl,TxtTaxCat.Text,
            TxtCreateDate.Text,CobAffForm.Text,TxtPer1.Text,Txtper2.Text,TxtPer3.Text,TxtPer4.Text,TxtDes1.Text,TxtDes2.Text,TxtDes3.Text,TxtDes4.Text,
            TxtAcc1.Text, TxtAcc2.Text, TxtAcc3.Text, TxtAcc4.Text, TxtStaDate.Text, CobInCre.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"), FlagType, Convert.ToInt16(IncNo2), txtGroupTypeCode.Text, txtGroupTypeName.Text, DtAllocate,
            txtPer5.Text, txtPer6.Text, txtPer7.Text, txtAcc5.Text, txtAcc6.Text, txtAcc7.Text, txtDes5.Text, txtDes6.Text, txtDes7.Text, Txtstatename.Text, TxtEffectiveFrom.Text, TCSRevision,TxtRevReason.Text);


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                chkPurchase.Checked = true;
                CodeGen();
                SW.SetFunctionalrights("Accounts", "Tax Master");
                SW.SWFormButtonStatus(this, "Save");
                GrdLocation.Rows.Clear();
                FillLocation();
                TxtTax.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void CodeGen()
        {

            try
            {
                if (StrAction == "Save")
                {

                    chkSales.Enabled = true;
                    chkPurchase.Enabled = true;
                    
                    if (chkSales.Checked == true)
                    {
                        int IntIncNo = SW.SWGetMaxCode1("Tbl_TaxMaster", "IncNo", "Sales", "1", "", "");
                        TxtTax.Text = "S" + "" + Convert.ToString(String.Format("{0:D5}", IntIncNo));
                    }


                    else if (chkPurchase.Checked == true)
                    {
                        int IntIncNo = SW.SWGetMaxCode1("Tbl_TaxMaster", "IncNo", "Purchase", "1", "", "");
                        TxtTax.Text = "P" + "" + Convert.ToString(String.Format("{0:D5}", IntIncNo));
                    }

                    else
                    {
                        chkPurchase.Checked = true;
                        int IntIncNo = SW.SWGetMaxCode1("Tbl_TaxMaster", "IncNo", "Purchase", "1", "", "");
                        TxtTax.Text = "P" + "" + Convert.ToString(String.Format("{0:D5}", IntIncNo));
                    }
                    FillLocation();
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


        public void DisplayHeaderTable(String LocationCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectTaxMaster(Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                CobGroup.Text = dt.Rows[0]["GroupType"].ToString();
                TxtTax.Text = dt.Rows[0]["TaxCode"].ToString();
                TxtPer.Text = dt.Rows[0]["percentage"].ToString();
                TxtDes.Text = dt.Rows[0]["Description"].ToString();

                TxtTax.Text = dt.Rows[0]["TaxCode"].ToString();

                CobAffForm.Text = dt.Rows[0]["AffectedForm"].ToString();
                TxtTaxCat.Text = dt.Rows[0]["TaxCategory"].ToString();
                TxtCreateDate.Text = Convert.ToDateTime(dt.Rows[0]["CreateDate"]).ToString("dd/MM/yyyy");

                TxtStaDate.Text = Convert.ToDateTime(dt.Rows[0]["StatusDate"]).ToString("dd/MM/yyyy");
                CobInCre.Text = dt.Rows[0]["EligibleCredit"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);

                txtGroupTypeCode.Text = dt.Rows[0]["TaxGroupCode"].ToString();
                txtGroupTypeName.Text = dt.Rows[0]["TaxGroupName"].ToString();




                ChkYes.Checked = false;
                chkNo.Checked=false;
                chkPurchase.Checked=false;
                chkSales.Checked=false;

                if (dt.Rows[0]["Yes"].ToString() == "1")
                {
                    ChkYes.Checked = true;

                }

                if (dt.Rows[0]["No"].ToString() == "1")
                {
                    chkNo.Checked = true;

                }

                if (dt.Rows[0]["Purchase"].ToString() == "1")
                {
                    chkPurchase.Checked = true;

                }

                if (dt.Rows[0]["Sales"].ToString() == "1")
                {
                    chkSales.Checked = true;

                }
                
                TxtPer1.Text = dt.Rows[0]["SPercentage1"].ToString();
                Txtper2.Text = dt.Rows[0]["SPercentage2"].ToString();
                TxtPer3.Text = dt.Rows[0]["SPercentage3"].ToString();
                TxtPer4.Text = dt.Rows[0]["SPercentage4"].ToString();
                txtPer5.Text = dt.Rows[0]["SPercentage5"].ToString();
                txtPer6.Text = dt.Rows[0]["SPercentage6"].ToString();
                txtPer7.Text = dt.Rows[0]["SPercentage7"].ToString();

                TxtDes1.Text = dt.Rows[0]["SDescription1"].ToString();
                TxtDes2.Text = dt.Rows[0]["SDescription2"].ToString();
                TxtDes3.Text = dt.Rows[0]["SDescription3"].ToString();
                TxtDes4.Text = dt.Rows[0]["SDescription4"].ToString();
                txtDes5.Text = dt.Rows[0]["SDescription5"].ToString();
                txtDes6.Text = dt.Rows[0]["SDescription6"].ToString();
                txtDes7.Text = dt.Rows[0]["SDescription7"].ToString();


                TxtAcc1.Text = dt.Rows[0]["AccCode1"].ToString();
                TxtAcc2.Text = dt.Rows[0]["AccCode2"].ToString();
                TxtAcc3.Text = dt.Rows[0]["AccCode3"].ToString();
                TxtAcc4.Text = dt.Rows[0]["AccCode4"].ToString();
                txtAcc5.Text = dt.Rows[0]["AccCode5"].ToString();
                txtAcc6.Text = dt.Rows[0]["AccCode6"].ToString();
                txtAcc7.Text = dt.Rows[0]["AccCode7"].ToString();
                Txtstatename.Text = dt.Rows[0]["StateName"].ToString();
                TxtEffectiveFrom.Text = dt.Rows[0]["EffectiveFrom"].ToString();
                TxtRevReason.Text = dt.Rows[0]["RevReason"].ToString();
                if (dt.Rows[0]["TCSRevision"].ToString() == "1")
                {
                    ChkRevisionTCS.Checked = true;

                }
                if (txtGroupTypeName.Text == "TCS")
                {
                    LblEffectiveFrom.Visible = true;
                    TxtEffectiveFrom.Visible = true;
                    DTPEffective.Visible = true;
                    ChkRevisionTCS.Visible = true;
                    label13.Visible = true;
                    TxtRevReason.Visible = true;
                }
                chkPurchase.Enabled = false;
                chkSales.Enabled = false;

            }
        }

        public void DisplayDtTable(String TaxCode2,String Type)
        {
            try
            {
                GrdLocation.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                string TaxCode = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                dt = BL.SelectTaxMaster(TaxCode, "SelectDt");
                if (dt.Rows.Count > 0)
                {
                    GrdLocation.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                        if (dt.Rows[i]["Applicable"].ToString() == "1")
                        {
                            GrdLocation.Rows[i].Cells[2].Value = 1;
                        }
                        else
                        {
                            GrdLocation.Rows[i].Cells[2].Value = 0;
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

        private void FillGrid()
        {
            try
            {
                GrdType.Rows.Clear();
                dt = BL.SelectTaxMaster("", "Fill");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["TaxGroupName"].ToString();
                        GrdType.Rows[i].Cells[1].Value = dt.Rows[i]["TaxCode"].ToString(); ;
                         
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



        private void FillLocation()
        {
            try
            {
                GrdLocation.Rows.Clear();
                dt = BL.SelectTaxMaster("", "Location");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString(); ;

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
        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[1].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "Tax Master");
                        //FrmTaxMaster_Activated("", e);
                        LblEffectiveFrom.Visible = false;
                        TxtEffectiveFrom.Visible = false;
                        DTPEffective.Visible = false;
                        ChkRevisionTCS.Visible = false;
                        label13.Visible = false;
                        TxtRevReason.Visible = false;
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "SelectDt");
                        tbCntrlStax.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Tax Master");
                        //FrmTaxMaster_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectTaxMaster(Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Tax Master");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdLocation.Rows.Clear();
                    FillLocation();
                    chkPurchase.Checked = true;
                    LblEffectiveFrom.Visible = false;
                    TxtEffectiveFrom.Visible = false;
                    DTPEffective.Visible = false;
                    ChkRevisionTCS.Visible = false;
                    label13.Visible = false;
                    TxtRevReason.Visible = false;
                    CodeGen();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSTranNo.Clear();
                GrdType.Rows.Clear();
                FillGrid();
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
            try
            {
                switch (_strOpt)
                {
                    case "TaxMaster":
                        SW.SWComSearch("Select TaxGroupName,TaxCode From Tbl_TaxMaster", "TaxMaster", "TaxGroupName", "TaxCode", this, "", "Tax Group Name", "Tax Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "GroupCode":
                        SW.SWComSearch("Select TaxGroupCode,Description From Tbl_TaxGroup", "TaxGroupCode", "TaxGroupCode", "Description", this, "", "Tax Group Code", "Tax Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    
                    case "Cost":
                        SW.SWComSearch("Select distinct CostCenter from Tbl_EmployeeMaster", "Cost", "CostCenter", "", this, "", "Cost Center", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Shift":
                        SW.SWComSearch("Select distinct ShiftName,StartTime,EndTime from Tbl_Shift", "Shift", "ShiftName", "StartTime", this, "", "Shift Name", "Start Time", "Asc", "EndTime", "End Time", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Depart":
                        SW.SWComSearch("Select DepartmentName,DepartmentCode from Tbl_DepartmentMaster", "Depart", "DepartmentName", "DepartmentCode", this, "", "Department Name", "Department Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employee":
                        SW.SWComSearch("Select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Account":
                        SW.SWComSearch("select distinct acccode,accname from tbl_account", "Account", "acccode", "accname", this, "", "Account Code", "Account Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                   
                    case "State":
                        SW.SWComSearch("select distinct statecode,stateName from Tbl_State ", "State", "statecode", "stateName", this, "", "State Code", "State Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "TaxMaster":
                    TxtSTranNo.Text = FrmView.ListSubVar;
                    break;
                case "State":
                    Txtstatename.Text = FrmView.ListSubVar;
                    break;

                case "TaxGroupCode":
                    txtGroupTypeCode.Text = FrmView.listvar;
                    txtGroupTypeName.Text = FrmView.ListSubVar;
                    if (FrmView.ListSubVar == "TCS")
                    {
                        LblEffectiveFrom.Visible = true;
                        TxtEffectiveFrom.Visible = true;
                        DTPEffective.Visible = true;
                        ChkRevisionTCS.Visible = true;
                        label13.Visible = true;
                        TxtRevReason.Visible = true;
                    }
                    else
                    {
                        LblEffectiveFrom.Visible = false;
                        TxtEffectiveFrom.Visible = false;
                        DTPEffective.Visible = false;
                        ChkRevisionTCS.Visible = false;
                        label13.Visible = false;
                        TxtRevReason.Visible = false;
                    }
                    
                     
                break;

                case "Location":
                    //TxtLocationCode.Text = FrmView.listvar;
                    //TxtLocName.Text = FrmView.ListSubVar;
                    //CodeGen();

                    int RowCount = GrdLocation.RowCount;
                        if ((GrdLocation.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdLocation, FrmView.listvar, 0))
                            {
                                RowCount = GrdLocation.RowCount;
                                GrdLocation.Rows.Add();
                                GrdLocation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdLocation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdLocation.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdLocation.CurrentCell = GrdLocation.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Location Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdLocation, FrmView.listvar, 0))
                            {
                                RowCount = GrdLocation.RowCount;
                                GrdLocation.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdLocation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdLocation.CurrentRow.Cells[2].Selected = true;
                                GrdLocation.CurrentCell = GrdLocation.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Location Code Already Exists", SW.strCompanyName);
                            }
                        }

                    break;

                case "Account":

                    if (flag1 == 1)
                    {
                        TxtAcc1.Text = FrmView.listvar;
                        TxtDes1.Text = FrmView.ListSubVar;
                    }
                    else if (flag2 == 1)
                    {
                        TxtAcc2.Text = FrmView.listvar;
                        TxtDes2.Text = FrmView.ListSubVar;
                    }
                    else if (flag3 == 1)
                    {
                        TxtAcc3.Text = FrmView.listvar;
                        TxtDes3.Text = FrmView.ListSubVar;
                    }
                    else if (flag4 == 1)
                    {
                        TxtAcc4.Text = FrmView.listvar;
                        TxtDes4.Text = FrmView.ListSubVar;
                    }

                    else if (flag5 == 1)
                    {
                        txtAcc5.Text = FrmView.listvar;
                        txtDes5.Text = FrmView.ListSubVar;
                    }

                    else if (flag6 == 1)
                    {
                        txtAcc6.Text = FrmView.listvar;
                        txtDes6.Text = FrmView.ListSubVar;
                    }

                    else if (flag7 == 1)
                    {
                        txtAcc7.Text = FrmView.listvar;
                        txtDes7.Text = FrmView.ListSubVar;
                    }


                    break;


                //case "Cost":
                //    TxtCostCenter.Text = FrmView.listvar;
                    
                //    break;

                //case "Depart":
                //    TxtDepart.Text = FrmView.listvar;

                //    break;

                //case "Shift":
                //    TxtShift.Text = FrmView.listvar;
                //    TxtStart.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("HH:mm");
                //    TxtEnd.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("HH:mm");
                //    break;

                //case "Employee":
                //    int RowCount = GrdTDSEstimation.RowCount;
                //    if ((GrdTDSEstimation.CurrentCell.RowIndex + 1) == RowCount)
                //    {
                //        RowCount = GrdTDSEstimation.RowCount;
                //        GrdTDSEstimation.Rows.Add();
                //        GrdTDSEstimation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                //        GrdTDSEstimation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                //    }
                //    else
                //    {
                //        GrdTDSEstimation.CurrentRow.Cells[0].Value = FrmView.listvar;
                //        GrdTDSEstimation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                //    }
                //    break;
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Tax Master");
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    FillGrid();
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdTDSEstimation.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdType.Rows.Clear();
                con = SW.SwotConnection();
                DataTable dtf = new DataTable();
                dtf = BL.SelectTaxMaster(TxtSTranNo.Text, "SelectHd");
                GrdType.Rows.Clear();
                if (dtf.Rows.Count > 0)
                {
                    for (int i = 0; i < dtf.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();

                        GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["TaxGroupName"].ToString();
                        GrdType.Rows[i].Cells[1].Value = dtf.Rows[i]["TaxCode"].ToString();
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

        

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TaxMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TaxMaster");
                        FrmView Frmv = new FrmView(this, "TaxMaster");
                        Frmv.ShowDialog();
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

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                }
                if (txtGroupTypeName.Text == "TCS")
                {
                    if (ChkRevisionTCS.Checked == false)
                    {
                        MessageBox.Show("Select the Revision CheckBox");
                        ChkRevisionTCS.Focus();
                        return;
                    }
                    else
                    {
                        if (TxtEffectiveFrom.Text == "")
                        {
                            MessageBox.Show("Effective From Should Not Be Empty");
                            TxtEffectiveFrom.Focus();
                            return;
                        }
                        else if (TxtRevReason.Text == "")
                        {
                            MessageBox.Show("Revision Reason Should Not Be Empty");
                            TxtRevReason.Focus();
                            return;
                        }
                    }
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("TaxMaster");
                FrmView Frmv = new FrmView(this, "TaxMaster");
                Frmv.ShowDialog();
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                
                //CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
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

        private void TxtTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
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
                 
        private void FrmTaxMaster_Load(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Save";
                CodeGen();
                chkSales.Enabled = true;
                chkPurchase.Enabled = true;
                chkPurchase.Checked = true;

                SW.SWFormColor(this);
                
                SW.SWGridColor(GrdType);
                
                SW.SWRowHeaderNo(GrdType);


                SW.SWFormColor(this);
                
                SW.SWGridColor(GrdLocation);
                SW.SWRowHeaderNo(GrdLocation);


                SW.SetFunctionalrights("Accounts", "Tax Master");
                StrAction = "Save";
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");
                txtGroupTypeCode.Focus();
                LblEffectiveFrom.Visible = false;
                TxtEffectiveFrom.Visible = false;
                DTPEffective.Visible = false;
                ChkRevisionTCS.Visible = false;
                label13.Visible = false;
                TxtRevReason.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTaxMaster_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Tax Master");
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTaxMaster_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Abatement", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Abatement", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblCostHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblCostHelp.Visible = false;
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
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

            if (TxtLocationCode.Text != "")
            {
                CobGroup.Items.Clear();
                CobGroup.Text = "";


                CobGroup.Items.Remove(CobGroup.Text);
                CobGroup.SelectedIndex = -1;
                CobGroup.SelectedValue = "";
                DataTable DT = BL.SelectTaxMaster("","Group");
                if (DT.Rows.Count > 0)
                {
                     
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {

                        CobGroup.Items.Add(DT.Rows[i]["TaxGroupCode"].ToString());
                        //TxtDes.Text = DT.Rows[i]["Description"].ToString();
                        

                    }

                }
                 
            }

        }

        private void TxtDes1_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 1; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;
            
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes2_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 1; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes3_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 0; flag3 = 1; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes4_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 1; flag5 = 0; flag6 = 0; flag7 = 0;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {


                flag1 = 1; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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

        private void TxtDes2_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 1; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;
   
                
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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

        private void TxtDes3_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 1; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;
                
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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

        private void TxtDes4_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 1; flag5 = 0; flag6 = 0; flag7 = 0;
                
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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

        private void TxtDes1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {


                flag1 = 1; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void TxtDes2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try

            {


                flag1 = 0; flag2 = 1; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void TxtDes3_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {


                flag1 = 0; flag2 = 0; flag3 = 1; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 0;

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void TxtDes4_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 1; flag5 = 0; flag6 = 0; flag7 = 0;


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCreateDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtStaDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPer.Text)))
                    {
                        TxtPer.Text = "0.00";
                        TxtPer.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPer1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPer1.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPer1.Text)))
                    {
                        TxtPer1.Text = "0.00";
                        TxtPer1.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer1.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtper2_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (Txtper2.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(Txtper2.Text)))
                    {
                        Txtper2.Text = "0.00";
                        Txtper2.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(Txtper2.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPer3_KeyPress(object sender, KeyPressEventArgs e)
        {


            try
            {
                if (TxtPer3.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPer3.Text)))
                    {
                        TxtPer3.Text = "0.00";
                        TxtPer3.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer3.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPer4_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtPer4.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPer4.Text)))
                    {
                        TxtPer4.Text = "0.00";
                        TxtPer4.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer4.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes1_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes1_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes2_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes2_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes3_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes3_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes4_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes4_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLocation, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdLocation);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdLocation.Rows.Insert(GrdLocation.CurrentRow.Index, DataGrid);
                }
                

                 
                if (e.KeyCode == Keys.F1)
                {
                    //if (GrdLocation.CurrentCell.ColumnIndex==0)
                    //{
                    //    Callsearch("Location");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    //    FrmV.ShowDialog(this);
                    // }
                }


                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void GrdLocation_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {


            //try
            //{
            //    if (GrdLocation.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Location");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
            //        FrmV.ShowDialog(this);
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

        private void txtGroupTypeCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("GroupCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGroupTypeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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

        private void txtGroupTypeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GroupCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void txtGroupTypeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;
                //if (txtGroupTypeCode.Text == "TCS")
                //{
                //    LblEffectiveFrom.Visible = true;
                //    TxtEffectiveFrom.Visible = true;
                //    DTPEffective.Visible = true;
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

        private void txtGroupTypeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = true;
                //if (txtGroupTypeCode.Text == "TCS")
                //{
                //    LblEffectiveFrom.Visible = true;
                //    TxtEffectiveFrom.Visible = true;
                //    DTPEffective.Visible = true;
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

        private void GrdLocation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (GrdLocation.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("GroupCode");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
            //        FrmV.ShowDialog(this);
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

        private void chkSales_Click(object sender, EventArgs e)
        {
            if (chkSales.Checked == true)
            {
                chkPurchase.Checked = false;
                CodeGen();
            }


        }

        private void chkPurchase_Click(object sender, EventArgs e)
        {

            if (chkPurchase.Checked == true)
            {
                chkSales.Checked = false;
                CodeGen();
            }

        }

        private void chkPurchase_CheckedChanged(object sender, EventArgs e)
        {
            if (chkPurchase.Checked == true)
            {
                chkSales.Checked = false;
                CodeGen();
            }
        }

        private void chkSales_CheckedChanged(object sender, EventArgs e)
        {

            if (chkSales.Checked == true)
            {
                chkPurchase.Checked = false;
                CodeGen();
            }
        }

        private void chkNo_CheckedChanged(object sender, EventArgs e)
        {
            if (chkNo.Checked == true)
            {
                ChkYes.Checked = false;
                 
            }
        }

        private void chkNo_Click(object sender, EventArgs e)
        {
            if (chkNo.Checked == true)
            {
                ChkYes.Checked = false;

            }
        }

        private void ChkYes_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkYes.Checked == true)
            {
                chkNo.Checked = false;

            }
        }

        private void ChkYes_Click(object sender, EventArgs e)
        {
            if (ChkYes.Checked == true)
            {
                chkNo.Checked = false;

            }
        }

        private void TxtStaDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            SW.SWDate(keyascii, TxtStaDate);
                            e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCreateDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtCreateDate);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDes_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }



        private void txtDes5_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes5_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes5_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 1; flag6 = 0; flag7 = 0;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes5_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 1; flag6 = 0; flag7 = 0;

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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


        private void txtDes5_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 1; flag6 = 0; flag7 = 0;


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void txtDes6_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes6_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes6_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 1; flag7 = 0;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes6_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 1; flag7 = 0;

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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


        private void txtDes6_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 1; flag7 = 0;


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void txtDes7_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes7_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes7_DoubleClick(object sender, EventArgs e)
        {
            flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 1;

            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtDes7_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 1;

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        CodeGen();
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


        private void txtDes7_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                flag1 = 0; flag2 = 0; flag3 = 0; flag4 = 0; flag5 = 0; flag6 = 0; flag7 = 1;


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void txtAcc7_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAcc6_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAcc5_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPer5_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtPer5.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtPer5.Text)))
                    {
                        txtPer5.Text = "0.00";
                        txtPer5.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer1.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPer6_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtPer6.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtPer6.Text)))
                    {
                        txtPer6.Text = "0.00";
                        txtPer6.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer1.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPer7_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (txtPer7.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(txtPer7.Text)))
                    {
                        txtPer7.Text = "0.00";
                        txtPer7.Focus();
                    }
                }

                SW.SWNumeric(Convert.ToString(TxtPer1.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAcc1_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAcc2_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAcc3_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAcc4_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(tbCntrlStax, e);
            base.OnKeyDown(e);

        }

        private void Txtstatename_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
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

        private void Txtstatename_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void Txtstatename_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("State");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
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

        private void Txtstatename_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TaxMaster");
                FrmV.ShowDialog(this);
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

        private void Txtstatename_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void DTPEffective_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffectiveFrom.Text = Convert.ToDateTime(DTPEffective.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffectiveFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtStaDate);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGroupTypeCode_TextChanged(object sender, EventArgs e)
        {
            //if (txtGroupTypeCode.Text == "TCS")
            //{
            //    LblEffectiveFrom.Visible = true;
            //    TxtEffectiveFrom.Visible = true;
            //    DTPEffective.Visible = true;
            //}
        }
    
    
    }
}
