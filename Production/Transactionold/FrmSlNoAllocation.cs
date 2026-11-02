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
    public partial class FrmSlNoAllocation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        //SqlConnection Con;

        
        private double EndSlNo;


        DataTable DtData2 = new DataTable();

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

        public FrmSlNoAllocation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmSlNoAllocation_Load(object sender, EventArgs e)
        {
           
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SetFunctionalrights("Production", "SlNo Allocation");    
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();


                DtData2 = new DataTable();
                DtData2.Columns.Add("AllocationNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("ItemCode", typeof(String));
                DtData2.Columns.Add("MfgLocation", typeof(String));
                DtData2.Columns.Add("BatchNo", typeof(String));
                DtData2.Columns.Add("SerialNo", typeof(String));
                DtData2.Columns.Add("BSlNo", typeof(double));
                DtData2.Columns.Add("SlNo", typeof(int));

                CmbProdType.Enabled = true;
                CmbProdType.Text = "FG";
                CmbSPrdType.Text = "FG";

                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CmbSPrdType.Text = "FG";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_SlNoAllocationHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                        txtAllocationNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        txtAllocationDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                        if (SW.SWValidateDate(Convert.ToDateTime(txtAllocationDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            txtAllocationDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DeleteTable(String Type)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.JobInitiationSelect(Type, TxtLocationCode.Text + txtAllocationNo.Text + "/" + TxtAccyear.Text,"","","","","","");
                ErrorResult = BL.checkErrorinDatatable(DtDelete);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtDelete.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtAllocateSlNo = new DataTable();


                if (StrAction == "Save")
                {
                    CodeGen();
                }


                 
                string com = TxtLocationCode.Text + txtAllocationNo.Text + "/" + TxtAccyear.Text;
                DataRow DRow = null;

         

                DtData2.Rows.Clear();
                if (txtMfgLocation.Text != "" & txtBatchNo.Text != "")
                {
                    DtData2 = BL.JobIniSlNo("SlNo", TxtLocationCode.Text, TxtItemCode.Text, txtMfgLocation.Text, txtBatchNo.Text, Convert.ToDouble(txtStslNo.Text), Convert.ToDouble(txtEndSlNo.Text), com.ToString(), TxtJobCardNo.Text, Convert.ToDouble(txtAllocationQty.Text));
                }
                
               

                DtAllocateSlNo = DtData2;

                DtInsert = BL.GetSlNoAllocation(com.ToString(), txtAllocationDate.Text, txtAllocationNo.Text, TxtAccyear.Text, TxtJobCardNo.Text, TxtJobdate.Text,
                TxtItemCode.Text, TxtGroupcode.Text, TxtUom.Text,TxtJobQty.Text,txtAllocationQty.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtLocationCode.Text, DtAllocateSlNo, txtMfgLocation.Text, txtBatchNo.Text, txtStslNo.Text, txtEndSlNo.Text,CmbProdType.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "SlNo Allocation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    CmbProdType.Text = "FG";
                    CmbProdType.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                    txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "JobCard":

                        SW.SWComSearch(" Select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.ItemName,a.JobCardQty from ViwSlNoAllocationPnd a,ViwItemApprovals b where a.ItemCode=b.ItemCode  and b.MainGroup='FG' and a.LocationCode = '" + TxtLocationCode.Text + "' and right(a.JobCardNo,9)='" + MdlAuto.StrAccYear + "' ", "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name","a.JobCardQty", "Pending Qty", "", "", "", "", "", 0, "");
                        break;

                    case "JobCardItem":
                        SW.SWComSearch(" Select distinct  from Tbl_JobCard", "JobCard", "JobCardNo", "JobCardDate", this, "", "JobCard No", "JobCard Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SlNoAllocation":
                        if (TxtSJobCardNo.Text == "" && TxtSItemCode.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.AllocationNo,A.AllocationDate,A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SlNoAllocation", "A.AllocationNo", "A.AllocationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text != "" && TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.AllocationNo,A.AllocationDate,A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.ItemCode = '" + TxtSItemCode.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SlNoAllocation", "A.AllocationNo", "A.AllocationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text != "" && TxtSItemCode.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.AllocationNo,A.AllocationDate,A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SlNoAllocation", "A.AllocationNo", "A.AllocationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        if (TxtSJobCardNo.Text == "" && TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.AllocationNo,A.AllocationDate,A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.ItemCode = '" + TxtSItemCode.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SlNoAllocation", "A.AllocationNo", "A.AllocationDate", this, "where", "JobInitiation No", "JobInitiation Date", "Desc", "A.JobCardNo", "JobCard No", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                            break;

                    case "SJobCard":
                        if (TxtSJobInitiation.Text == "" && TxtSItemCode.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSItemCode.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.AllocationNo = '" + TxtSJobInitiation.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text == "" && TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ItemCode = '" + TxtSItemCode.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSItemCode.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.JobCardNo,A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.AllocationNo = '" + TxtSJobInitiation.Text + "' and A.ItemCode = '" + TxtSItemCode.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SItem":
                        if (TxtSJobInitiation.Text == "" && TxtSJobCardNo.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSJobCardNo.Text == "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.AllocationNo = '" + TxtSJobInitiation.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text == "" && TxtSJobCardNo.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSJobInitiation.Text != "" && TxtSJobCardNo.Text != "")
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName from Tbl_SlNoAllocationHd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.AllocationNo = '" + TxtSJobInitiation.Text + "' and A.JobCardNo = '" + TxtSJobCardNo.Text + "' and A.ProductType = '" + CmbSPrdType.Text + "' and A.AllocationDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "SLocation":
                        SW.SWComSearch("Select distinct A.LocationCode,B.LocationName from Tbl_SlNoAllocationHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SlNoAllocation":
                        TxtSJobInitiation.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtJobCardNo.Focus();
                        txtMfgLocation.Text = "";
                        txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                        txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
                        CmbProdType.Text = "FG";
                        CmbProdType.Enabled = true;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocation.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar;
                        TxtJobdate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TxtJobQty.Text = FrmView.ListSubVar3;
                        
                        DataTable DTCall = BL.JobInitiationSelect("JobCardCallSearch",TxtJobCardNo.Text,"","","","","","");
                        if (DTCall.Rows.Count > 0)
                        {
                            TxtUom.Text = DTCall.Rows[0]["Uom"].ToString();
                            TxtGroupcode.Text = DTCall.Rows[0]["GroupCode"].ToString();
                            TxtGroupname.Text = DTCall.Rows[0]["GroupName"].ToString();
                            //// TxtJobQty.Text = DTCall.Rows[0]["JobCardQty"].ToString();
                        }

                        string SLNoStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);
                        if (SLNoStatus == "No")
                        {
                            txtMfgLocation.Text = "";
                            txtBatchNo.Text = "";
                        }
                        

                      
                        break;

                    case "SJobCard":
                        TxtSJobCardNo.Text = FrmView.listvar;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.listvar;
                        break;
 
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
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

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("JobWo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii == 8 || ascii == 46)
                    {
                        TxtJobCardNo.Clear();
                        txtAllocationDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobWo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                            FrmV.Show(this);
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

        public void DisplayHeaderTable(String AllocationNo, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SlNoAllocationSelect("Select", AllocationNo,"","","","","","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        TxtJobCardNo.Text = DT.Rows[i]["JobCardNo"].ToString();
                        if (Convert.ToString(DT.Rows[i]["AllocationDate"]) == "")
                        {
                            txtAllocationDate.Text = "";
                        }
                        else
                        {
                            txtAllocationDate.Text = Convert.ToDateTime(DT.Rows[i]["AllocationDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToString(DT.Rows[i]["JobCardDate"]) == "")
                        {
                            TxtJobdate.Text = "";
                        }
                        else
                        {
                            TxtJobdate.Text = Convert.ToDateTime(DT.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtItemCode.Text = DT.Rows[i]["ItemCode"].ToString();
                        TxtItemName.Text = DT.Rows[i]["ItemName"].ToString();
                        TxtGroupcode.Text = DT.Rows[i]["GroupCode"].ToString();
                        TxtGroupname.Text = DT.Rows[i]["GroupName"].ToString();
                        TxtUom.Text = DT.Rows[i]["Uom"].ToString();
                        TxtJobQty.Text = DT.Rows[i]["PendingQty"].ToString();
                        txtAllocationQty.Text = DT.Rows[i]["AllocationQty"].ToString();
                        txtMfgLocation.Text = DT.Rows[i]["MfgLocation"].ToString();
                        txtBatchNo.Text = DT.Rows[i]["BatchNo"].ToString();
                        txtStslNo.Text = DT.Rows[i]["StartNo"].ToString();
                        txtEndSlNo.Text = DT.Rows[i]["EndNo"].ToString();
                        CmbProdType.Text = DT.Rows[i]["ProductType"].ToString();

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


        private void TxtJobdate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtJobdate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchdate_KeyPress(object sender, KeyPressEventArgs e)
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
                        //SW.SWDate(keyascii, TxtSchdate);
                    }
                    else
                    {
                        e.Handled = true;
                    }

                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_KeyPress(object sender, KeyPressEventArgs e)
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
                //        SW.SWDate(keyascii, TxtJobInitiationDate);
                //    }
                //    else
                //    {
                //        e.Handled = true;
                //    }

                //    {
                //        e.Handled = false;
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJobdate.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                //TxtSchdate.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
                //if (TxtSchdate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobInitiation Date") == false)
                //    {
                //        TxtSchdate.Clear();
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtAllocationDate.Text = Convert.ToDateTime(Dtp3.Text).ToString("dd/MM/yyyy");
                if (txtAllocationDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("WO Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(txtAllocationDate.Text), "JobInitiation Date") == false)
                    {
                        txtAllocationDate.Clear();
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

        private void TxtCustname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTypename_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHlp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtJobdate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobdate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtJobdate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobdate.Text);
                    TxtJobdate.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSlNoAllocation_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    int ascii = Convert.ToInt16(e.KeyChar);
                    if (ascii == 8 || ascii == 46)
                    {

                        TxtJobCardNo.Clear();
                        txtAllocationDate.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        TxtGroupcode.Clear();
                        TxtGroupname.Clear();
                        TxtUom.Clear();
                        TxtJobQty.Clear();
                        return;
                    }
                    else
                    {
                        Callsearch("JobWo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                        FrmV.Show(this);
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

        private void TxtSchdate_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(label10, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchdate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                //if (TxtSchdate.Text.Length < 10)
                //{
                //    SW.IsDate(TxtSchdate.Text);
                //    TxtSchdate.Clear();
                //}
                //else if (TxtSchdate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobInitiation Date") == false)
                //    {
                //        TxtSchdate.Clear();
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls4, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWodate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (txtAllocationDate.Text.Length < 10)
                {
                    SW.IsDate(txtAllocationDate.Text);
                    txtAllocationDate.Clear();
                }
                 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobno_Validated(object sender, EventArgs e)
        {
            
        }


        private void TxtJobOrderQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
                //SW.SWNumeric(TxtJobQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccyear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtTypename_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotQty_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBuffQty_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSlNoAllocation_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "SlNo Allocation");
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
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

      

    

        private void TxtSJobInitiation_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 
                FillGrid();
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
            try
            {
                GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.SlNoAllocationSelect("FillGrid",TxtSJobInitiation.Text,CmbSPrdType.Text,TxtSJobCardNo.Text,TxtSItemCode.Text,TxtSLocCode.Text,TxtFrom.Text,TxtTo.Text);
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["AllocationNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["AllocationDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSlNoAllocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobIni", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobIni", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                BtnSubmit.Enabled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                       
                         
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "SlNo Allocation");
                        SW.SWFormButtonStatus(this, "Update");
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[4].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[5].Value);
                        string spJobInitNo = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        string[] spsjobInit;
                        spsjobInit = spJobInitNo.Split("/".ToCharArray());
                        txtAllocationNo.Text = spsjobInit[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccyear.Text = spsjobInit[1].ToString();


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Select");
                       
                        TbJobInitiation.SelectedTab = Add;
                        TxtJobCardNo.Focus();

                         CmbProdType.Enabled = false;
                    

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Production", "SlNo Allocation");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }



                        DataTable DtMaxInc = new DataTable();
                        DtMaxInc = BL.SlNoAllocationSelect("MaxIncNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"", "", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "");
                        if (DtMaxInc.Rows.Count > 0)
                        {
                            string MAxno = DtMaxInc.Rows[0]["AllocationNo"].ToString();

                            if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != MAxno)
                            {
                                MessageBox.Show("Delete Applicable Only Last Entry", SW.strCompanyName);
                                return;
                            }
                        }


                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This JobCard No", "Tbl_PrdEntJob", "JobCardNo", Convert.ToString(GrdType.CurrentRow.Cells[8].Value), "", "", "Production Entry"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SlNoAllocationSelect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"","","","","","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSJobInitiation.Clear();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SlNoAllocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_Enter(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobInitiation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SlNoAllocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSJobInitiation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SlNoAllocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSJobInitiation_Leave(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = false;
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

                TxtSJobCardNo.Clear();
                TxtSJobInitiation.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocation.Clear();

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                CmbSPrdType.Text = "FG";

                GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.SlNoAllocationSelect("FillGrid", TxtSJobInitiation.Text, CmbSPrdType.Text, TxtSJobCardNo.Text, TxtSItemCode.Text, "BtnShowAll", TxtFrom.Text, TxtTo.Text);
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["AllocationNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["AllocationDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();
                    GrdType.Rows[i].Cells[8].Value = DT.Rows[i]["JobCardNo"].ToString();
                }
                TxtSJobInitiation.Focus();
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

                string SLNoStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);
                
                if (BtnSubmit.Text == "&Submit")
                {
                        StrAction = "Save";
   
                       if (SLNoStatus == "Yes")
                        {
                            if (ChkSlNo("ChkSlNoNew") == false)
                            {
                                MessageBox.Show("Already Allocated This Serial No Range", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                return;
                            }
                        }

                }
                else
                {

                    DataTable DtMaxInc = new DataTable();
                    DtMaxInc = BL.SlNoAllocationSelect("MaxIncNo",Convert.ToString(TxtLocationCode.Text + txtAllocationNo.Text + "/" + TxtAccyear.Text),"", "", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "");
                    if (DtMaxInc.Rows.Count > 0)
                    {
                        string MAxno = DtMaxInc.Rows[0]["AllocationNo"].ToString();

                        if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != MAxno)
                        {
                            MessageBox.Show("Update Applicable Only Last Entry", SW.strCompanyName);
                            return;
                        }
                    }


                    if (SLNoStatus == "Yes")
                    {
                        if (ChkSlNo("ChkSlNoOld") == false)
                        {
                            MessageBox.Show("Already Allocated This Serial No Range", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                    }

                    if (SW.ChkReverseData("This JobCard No", "Tbl_PrdEntJob", "JobCardNo", Convert.ToString(TxtJobCardNo.Text), "", "", "Production Entry"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (txtAllocationNo.Text == "")
                {
                    MessageBox.Show("AllocationNo  should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtAllocationNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "SlNo Allocation");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                  
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    CmbSPrdType.Text = "FG";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                    txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
                    ///  FillGrid();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbJobInitiation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJobInitiation.SelectedTab.Text == "Edit")
                {
                     
                    CmbSPrdType.Text = "FG";
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                  
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbSPrdType.Text = "FG"; 
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    txtMfgLocation.Text = SW.SWGet_Name("MfgPreFix", "Tbl_MfgLocation", "MfgCode", TxtLocationCode.Text);
                    txtBatchNo.Text = DateTime.Now.Year + "" + string.Format("{0:D2}", DateTime.Now.Month);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLoc, LblHlp, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlp.Visible = false;
                CodeGen();
            }
        }

        private void TxtJobOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    SW.VisibleF1Hlp(lbls3, LblHlp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtJobOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtJobOrderNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    SW.VisibleF1Hlp(lbls5, LblHlp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtJobCardNo.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtGroupcode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobOrderNo_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtUom.Clear();
            TxtJobQty.Text = "0";
            txtAllocationQty.Text = "0";
           
        }

        

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            TxtJobCardNo.Clear();
            txtAllocationDate.Clear();
            txtAllocationNo.Clear();
            TxtAccyear.Clear();
            TxtJobdate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtGroupcode.Clear();
            TxtGroupname.Clear();
            TxtUom.Clear();
            TxtJobQty.Text = "0";
           
        }

       

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {
            TxtUom.Clear();
            TxtJobQty.Text = "0";
        }


        


        private void TxtJobQty_Enter(object sender, EventArgs e)
        {
            TxtJobQty.SelectAll();
        }

        private void TxtJobQty_TextChanged(object sender, EventArgs e)
        {
             
        }


        private void JobSerialNo()
        {
            if (BtnSubmit.Text == "&Submit")
            {


                string SlStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);


                if (SlStatus == "Yes")
                {

                    DataTable Dt = new DataTable();

                    if (TxtJobQty.Text == "")
                    {
                        TxtJobQty.Text = "0.0";
                    }


                    string SubGroup = SW.SWGet_Name("SubGroup", "ViwItem", "ItemCode", TxtItemCode.Text);

                    if (Convert.ToDouble(txtAllocationQty.Text) > 0 && txtBatchNo.Text != "" && txtMfgLocation.Text != "")
                    {

                        double JobQty = Convert.ToDouble(txtAllocationQty.Text);

                        if (txtStslNo.Text == "")
                        {
                            Dt = BL.JobInitiationSlNo("StartNo", TxtLocationCode.Text, TxtItemCode.Text, txtMfgLocation.Text, txtBatchNo.Text, SubGroup, 0, 0, "");
                            if (Dt.Rows.Count > 0)
                            {
                                txtStslNo.Text = Dt.Rows[0]["SlNo"].ToString();
                                double StNo = Convert.ToDouble(txtStslNo.Text);
                                double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                                txtEndSlNo.Clear();
                                txtEndSlNo.Text = EndingNo.ToString();
                            }
                        }

                        else
                        {
                            double StNo = Convert.ToDouble(txtStslNo.Text);
                            double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                            txtEndSlNo.Clear();
                            txtEndSlNo.Text = EndingNo.ToString();
                        }

                    }

                }

            }
        }



        private void JobSerialNoUpdate()
        {

            string SlStatus = SW.SWGet_Name("SerialNoApplicable", "ViwItemApprovals", "ItemCode", TxtItemCode.Text);


            if (SlStatus == "Yes")
            {

                DataTable Dt = new DataTable();

                if (TxtJobQty.Text == "")
                {
                    TxtJobQty.Text = "0.0";
                }



                if (Convert.ToDouble(txtAllocationQty.Text) > 0 && txtStslNo.Text != "")
                {
                    double StNo = Convert.ToDouble(txtStslNo.Text);
                    double JobQty = Convert.ToDouble(txtAllocationQty.Text);
                    double EndingNo = Convert.ToDouble(FindEndOfSlNo(StNo, JobQty));
                    txtEndSlNo.Text = EndingNo.ToString();

                }
            }

        }


        private double FindEndOfSlNo(double StNo, double Count)
        {
            if (StNo > 0 & Count > 0)
            {
                EndSlNo = StNo + (Count - 1);
                return EndSlNo;
            }
            return EndSlNo;
        }

        private void txtMfgLocation_TextChanged(object sender, EventArgs e)
        {
            JobSerialNo();
        }

        private void txtBatchNo_TextChanged(object sender, EventArgs e)
        {
            JobSerialNo();
        }

        private void txtMfgLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtEndSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtStslNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           e.Handled = true;
        }


        private bool ChkSlNo(string Type)
        {
            bool ChkSlNo = true;
            
            string ItemSubGroup = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
            DataTable DTSlchk = new DataTable();
            DTSlchk = BL.JobInitiationSlNo(Type, TxtLocationCode.Text, TxtItemCode.Text, txtMfgLocation.Text, txtBatchNo.Text, ItemSubGroup, Convert.ToDouble(txtStslNo.Text), Convert.ToDouble(txtEndSlNo.Text),TxtLocationCode.Text+""+txtAllocationNo.Text+"/"+TxtAccyear.Text);
            if (DTSlchk.Rows.Count > 0)
            {
                if (DTSlchk.Rows[0]["SlNoCount"] != DBNull.Value)
                {
                    int SlCount = Convert.ToInt16(DTSlchk.Rows[0]["SlNoCount"]);
                    if (SlCount > 0)
                    {
                        ChkSlNo = false;
                       
                    }
                }
            }
            return ChkSlNo;
        
        }

        private void txtStslNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" || TxtJobQty.Text != "")
                {
                    JobSerialNo();
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }

        private void txtStslNo_Validated(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" || TxtJobQty.Text != "")
                {
                    JobSerialNo();
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCardNo,label25,0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSJobCardNo_Leave(object sender, EventArgs e)
        {
            try
            {
               label25.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, label25, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }


        private void CmbSPrdType_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtFrom_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocation, label25, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SlNoAllocation");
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

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtSLocation_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtJobQty_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSJobCardNo.Clear();
            TxtSJobInitiation.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtSLocCode.Clear();
            TxtLocationCode.Clear();
            CmbSPrdType.Text = "FG";
            FillGrid();
        }

        private void txtAllocationQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               SW.SWNumeric(txtAllocationQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAllocationQty_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtJobCardNo.Text != "" && TxtJobQty.Text != "" && txtAllocationQty.Text!="")
                {
                    if (Convert.ToDouble(txtAllocationQty.Text) > Convert.ToDouble(TxtJobQty.Text))
                    {
                        MessageBox.Show("JobInitiation Qty Should not greater then JobCard Qty", SW.strCompanyName, MessageBoxButtons.OK);
                        txtAllocationQty.Text = "0.0";
                        txtAllocationQty.Focus();
                        return;
                    }
                    JobSerialNo();
                }

                if (txtAllocationQty.Text == "" || txtAllocationQty.Text == "0")
                {
                    txtStslNo.Text = "";
                    txtEndSlNo.Text = "";
                }
            }
            else if (BtnSubmit.Text == "&Update")
            {
                JobSerialNoUpdate();
            }
        }

        private void txtBatchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
    }
}
            
      