using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class CustWoItem : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        private int Release = 8;
        int IncNo;
        public CustWoItem()
        {
            InitializeComponent();
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_SaleClassficationHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtTransNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
              //  TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTransDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTransDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                    //BtnBom.Visible = true;
                }
                else
                {
                    StrAction = "Update";
                    //BtnBom.Visible = false;

                }

                 if (SW.ValidateForm(this))
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GridWoItem))
                            {
                                if (ChkRepeatDataFour("Tbl_SaleClassficationhd", "LocationCode", TxtLocationCode.Text, "Month", CmbMonth.Text, "year", TxtYear.Text, TxtCustCode.Text, "CustomerCode"))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Entry Already Exists");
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
        public bool ChkRepeatDataFour(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, string strFieldName2, string strData2, string strData3, string strFieldName3)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' and " + strFieldName2 + "='" + strData2 + "' and " + strFieldName3 + "='" + strData3 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        private void btCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            SW.SWFormButtonStatus(this, StrAction);

            SW.SetFunctionalrights("Marketing", "Sale Classfication");
            GridWoItem.Rows.Clear();
            SW.SWCntrlsClear(this);
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
            CodeGen();
            TxtLocationCode.Focus();
            
           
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



        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtTransNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("MinimumStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("Slno", typeof(string)));
            
            for (int i = 0; i < GridWoItem.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TransNo"] = com;
                DRow["ItemCode"] = Convert.ToString(GridWoItem.Rows[i].Cells[0].Value);
                DRow["Type"] = Convert.ToString(GridWoItem.Rows[i].Cells[3].Value);
                DRow["MinimumStock"] = Convert.ToString(GridWoItem.Rows[i].Cells[4].Value);
                DRow["Slno"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.SaleClass(com, TxtTransDate.Text, TxtTransNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            TxtLocationCode.Text,TxtCustCode.Text,TxtPrepareByCode.Text , FlagType, DtAllocate,CmbMonth.Text,TxtYear.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Marketing", "Sale Classfication");
                GridWoItem.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
               
              
             
                SW.SWFormButtonStatus(this, StrAction);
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
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM Tbl_CustPo1Hd A,Tbl_Location B where A.LocationCode = B.LocationCode", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Customer":
                        SW.SWComSearch("Select distinct a.CustomerCode,b.CustomerName from Tbl_CustPo1Hd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.Locationcode='" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                         case "EditCustomer":
                        SW.SWComSearch("SELECT distinct A.CustomerCode,B.CustomerName FROM Tbl_SaleClassficationhd A,Tbl_customerHt B where A.CustomerCode = B.CustomerCode", "EditCustomer", "A.CustomerCode", "B.CustomerName", this, "where", "Customer Code", "Customer Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;
                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "EditCustomer":
                        
                        TxtSCustCode.Text = FrmView.listvar;
                        TxtSCustName.Text = FrmView.ListSubVar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CustWoItem_Load(object sender, EventArgs e)
        {
            CodeGen();
            FillGrid();
            SW.SetFunctionalrights("Marketing", "Sale Classfication");
            TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtPrepareByCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", MdlAuto.StrUserName);            
            TxtPrepareByName.Text = MdlAuto.StrUserName;
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {
                GridWoItem.Rows.Clear();
                DataTable Dt = new DataTable();
                DataTable Dt1 = new DataTable();
                Dt1 = BL.SelectSaleClass("", TxtLocationCode.Text, TxtCustCode.Text, "Runner", CmbMonth.Text, TxtYear.Text);
                Dt = BL.SelectSaleClass("", TxtLocationCode.Text, TxtCustCode.Text, "Get", CmbMonth.Text, TxtYear.Text);
                string a = "Stranger";
             
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {

                        var Results = from row in Dt1.AsEnumerable()
                                      where ((row.Field<string>("PartCode") == Dt.Rows[i]["partno"].ToString()))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            a = Found.Rows[0]["Category"].ToString();
                        }

                        GridWoItem.Rows.Add();
                        GridWoItem.Rows[i].Cells[0].Value = Dt.Rows[i]["partno"].ToString();
                        GridWoItem.Rows[i].Cells[1].Value = SW.SWGetTblFld("customerpartno", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["partno"].ToString(), "", "", "", "");
                        GridWoItem.Rows[i].Cells[2].Value = Dt.Rows[i]["partname"].ToString();
                        GridWoItem.Rows[i].Cells[3].Value = a;
                        GridWoItem.Rows[i].Cells[4].Value = "0.00";
                    }
                }
              SW.SWRowHeaderNo(GridWoItem);
            }

            catch (Exception ex)
            {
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
                    FrmV.Show(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {

        }


        private void FillGrid()
        {
            try
            {
                GrdEditSale.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectSaleClass("","", "", "FillGrid","","");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdEditSale.Rows.Add();
                        GrdEditSale.Rows[i].Cells[0].Value = Dt.Rows[i]["TransNo"].ToString();
                        GrdEditSale.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                        GrdEditSale.Rows[i].Cells[2].Value = Dt.Rows[i]["CustomerCode"].ToString();
                        GrdEditSale.Rows[i].Cells[3].Value = Dt.Rows[i]["CustomerName"].ToString();
                        GrdEditSale.Rows[i].Cells[4].Value = Dt.Rows[i]["Locationcode"].ToString();
                    }
                    SW.SWRowHeaderNo(GrdEditSale);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlSaleClass_SelectedIndexChanged(object sender, EventArgs e)
        {
            
            try
            {
                if (TblCtrlSaleClass.SelectedTab.Text == "Edit")
                {
                  
                    GridWoItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CodeGen();
                    
                    //txtCustRev.Visible = true;
                    //txtRevDt.Visible = true;
                    //TxtConsumables.Text = MdlAuto.StrUserName;
                }
                else if (TblCtrlSaleClass.SelectedTab.Text == "Cancel")
                {
                  
                    GridWoItem.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    //TxtConsumables.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
          try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("EditCustomer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditCustomer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SaleClassfication");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdEditSale.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectSaleClass("", "",TxtSCustCode.Text, "Textchanged","","");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count ; i++)
                    {
                        GrdEditSale.Rows.Add();
                        GrdEditSale.Rows[i].Cells[0].Value = Dt.Rows[i]["TransNo"].ToString();
                        GrdEditSale.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                        GrdEditSale.Rows[i].Cells[2].Value = Dt.Rows[i]["CustomerCode"].ToString();
                        GrdEditSale.Rows[i].Cells[3].Value = Dt.Rows[i]["CustomerName"].ToString();
                        GrdEditSale.Rows[i].Cells[4].Value = Dt.Rows[i]["Locationcode"].ToString();
                    }
                    SW.SWRowHeaderNo(GrdEditSale);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSCustCode.Clear();
            TxtSCustName.Clear();
            FillGrid();
        }

        private void GrdEditSale_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEditSale.CurrentCell.ColumnIndex == 5)
                    {
                      
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Marketing", "Sale Classfication");
                    //    SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                        //SW.SWFormButtonStatus(this, StrAction);

                        TxtLocationCode.Text = GrdEditSale.CurrentRow.Cells[4].Value.ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());

                        TxtTransNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value));
                        TblCtrlSaleClass.SelectedTab = Add;
                     
                       
                    }
                    else if (GrdEditSale.CurrentCell.ColumnIndex == 6)
                    {
                       
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Marketing", "Sale Classfication");
                        //SW.SetFunctionalrights("Quality", "Subcontractor Inspection");
                        //SW.SWFormButtonStatus(this, StrAction);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {


                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectSaleClass(Convert.ToString(GrdEditSale.CurrentRow.Cells[0].Value), "", "", "Delete","","");
                           
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }

                            SW.SWCntrlsClear(this);
                            //if (TxtLocationCode.Text == "")
                            //{
                            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            //}
                       
                            FillGrid();
                            CodeGen();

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


        private void DisplayHeaderTable(String TransNo)
        {
             
                DataTable Dt = new DataTable();
                Dt = BL.SelectSaleClass(TransNo, "", "", "SelectHd","","");
                if (Dt.Rows.Count > 0)
                {
                    TxtTransDate.Text = Convert.ToDateTime(Dt.Rows[0]["TransDate"]).ToString("dd/MM/yyyy");
                    TxtCustCode.Text = Dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Dt.Rows[0]["CustomerCode"].ToString());
                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Dt.Rows[0]["LocationCode"].ToString());
                    TxtPrepareByCode.Text = Dt.Rows[0]["PreparedBy"].ToString();
                    TxtPrepareByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[0]["PreparedBy"].ToString());
                    CmbMonth.Text = Dt.Rows[0]["Month"].ToString();
                    TxtYear.Text = Dt.Rows[0].ToString();
                }
        }
            private void DisplayDtTable(String TransNo)
            {
                try
                {
                    GridWoItem.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectSaleClass(TransNo, "", "", "SelectDt","","");
                    if (Dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt.Rows.Count ; i++)
                        {
                            GridWoItem.Rows.Add();
                            GridWoItem.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                            GridWoItem.Rows[i].Cells[1].Value = SW.SWGetTblFld("customerpartno", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridWoItem.Rows[i].Cells[2].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridWoItem.Rows[i].Cells[3].Value = Dt.Rows[i]["Type"].ToString();
                            GridWoItem.Rows[i].Cells[4].Value = Dt.Rows[i]["MinimumStock"].ToString();
                        }
                        SW.SWRowHeaderNo(GridWoItem);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }

            }

            private void GrdEditSale_Sorted(object sender, EventArgs e)
            {
                SW.SWRowHeaderNo(GrdEditSale);
            }

            private void BtnRefresh_Click(object sender, EventArgs e)
            {
                TxtYear.Text = SW.SWDateNow().ToString("yyyy");
                GridWoItem.Rows.Clear();
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtCustCode.Clear();
                TxtCustName.Clear();
                CmbMonth.SelectedIndex = -1;
                TxtPrepareByName.Clear();
            }

            private void button1_Click(object sender, EventArgs e)
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel Documents (*.xls)|*.xls";
                sfd.FileName = "export.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    //ToCsV(dataGridView1, @"c:\export.xls");
                    ToCsV(GridWoItem, sfd.FileName); // Here dataGridview1 is your grid view name
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            private void ToCsV(DataGridView GridWoItem, string filename)
            {
                string stOutput = "";
                // Export titles:
                string sHeaders = "";

                for (int j = 0; j < GridWoItem.Columns.Count; j++)
                    sHeaders = sHeaders.ToString() + Convert.ToString(GridWoItem.Columns[j].HeaderText) + "\t";
                stOutput += sHeaders + "\r\n";
                // Export data.
                for (int i = 0; i < GridWoItem.RowCount - 1; i++)
                {
                    string stLine = "";
                    for (int j = 0; j < GridWoItem.Rows[i].Cells.Count; j++)
                        stLine = stLine.ToString() + Convert.ToString(GridWoItem.Rows[i].Cells[j].Value) + "\t";
                    stOutput += stLine + "\r\n";
                }
                Encoding utf16 = Encoding.GetEncoding(1254);
                byte[] output = utf16.GetBytes(stOutput);
                FileStream fs = new FileStream(filename, FileMode.Create);
                BinaryWriter bw = new BinaryWriter(fs);
                bw.Write(output, 0, output.Length); //write the encoded file
                bw.Flush();
                bw.Close();
                fs.Close();
            } 
    }
}
