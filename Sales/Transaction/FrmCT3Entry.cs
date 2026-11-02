using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Text.RegularExpressions;

namespace SWOT_MFG
{
    public partial class FrmCT3Entry : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();       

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

        public FrmCT3Entry()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void DisplayDtTable(string SINo)
        {
            try
            {                
                DataSet DS = new DataSet();
                DS = BL.CT3Entryselect(SINo, "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCT1.Rows.Add();
                        GrdCT1.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ProductCode"].ToString();
                        GrdCT1.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ProductName"].ToString();
                        GrdCT1.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Quantity"].ToString();
                        GrdCT1.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdCT1.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();   
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String SINo)
        {
            try
            {                
                DataSet DS = new DataSet();
                DS = BL.CT3Entryselect(SINo, "SelectHd");               
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SIDate"]) == "")
                    {
                        TxtDate.Text = "";
                    }
                    else
                    {
                        TxtDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SIDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCT3OrdNo.Text = DS.Tables[0].Rows[0]["CT3OrderNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["CT3OrderDate"]) == "")
                    {
                        TxtCT3OrdDate.Text = "";
                    }
                    else
                    {
                        TxtCT3OrdDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["CT3OrderDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Validity"]) == "")
                    {
                        TxtValidity.Text = "";
                    }
                    else
                    {
                        TxtValidity.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["Validity"]).ToString("dd/MM/yyyy"));
                    }
                    TxtBearingNo.Text = DS.Tables[0].Rows[0]["SecurityBearingNo"].ToString();
                    TxtBearingRs.Text = DS.Tables[0].Rows[0]["BearingRs"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["BearingDate"]) == "")
                    {
                        TxtBearingDate.Text = "";
                    }
                    else
                    {
                        TxtBearingDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["BearingDate"]).ToString("dd/MM/yyyy"));
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        protected void CodeGen()
        {
            int _intIncNo = SW.SWGetMaxCode("Tbl_CT3EntryHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtSINo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtSINo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SINo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("RowNo", typeof(int)));

            for (int i = 0; i < GrdCT1.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SINo"] = Convert.ToString(com);
                DRow["ProductCode"] = Convert.ToString(GrdCT1.Rows[i].Cells[0].Value);
                DRow["ProductName"] = Convert.ToString(GrdCT1.Rows[i].Cells[1].Value);
                DRow["Quantity"] = Convert.ToString(GrdCT1.Rows[i].Cells[2].Value);
                DRow["UOM"] = Convert.ToString(GrdCT1.Rows[i].Cells[3].Value);
                DRow["Remarks"] = Convert.ToString(GrdCT1.Rows[i].Cells[4].Value);
                DRow["RowNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.CT3Entry(com.ToString(), TxtDate.Text, TxtSINo.Text, TxtAccYear.Text,
            TxtCT3OrdNo.Text, TxtCT3OrdDate.Text, TxtCustCode.Text, TxtCustName.Text, TxtValidity.Text,
            TxtBearingNo.Text, TxtBearingRs.Text, TxtBearingDate.Text, Type, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdCT1.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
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
                    case "CT3Entry":
                        SW.SWComSearch("select SINo,SIDate,CT3OrderNo,CT3OrderDate,CustomerCode,CustomerName from Tbl_CT3EntryHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "CT3Entry", "SINo", "SIDate", this, "where", "SINo", "Date", "Desc", "CT3OrderNo", "CT3 Order No", "CT3OrderDate", "CT3 Order Date", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select Distinct a.CustomerCode,b.CustomerName from Tbl_CustPo1Hd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Product":
                        SW.SWComSearch("select  B.PartNo,B.PartName,B.UOM,B.CustPartNo from Tbl_CustPo1Hd A,Tbl_CustPo1Dt B where A.WoNo=B.WoNo and A.CustomerCode='" + TxtCustCode.Text + "'", "Product", "B.PartNo", "B.PartName", this, "where", "Part No", "Part Name", "Asc", "B.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "CT3Entry":
                        //String sp = FrmView.listvar;
                        //String[] sps;
                        //sps = sp.Split("/".ToCharArray());
                        //TxtSINo.Text = sps[0];
                        //TxtAccYear.Text = sps[1];
                        //DisplayHeaderTable(FrmView.listvar);
                        //DisplayDtTable(FrmView.listvar);
                        TxtSWoNo.Text = FrmView.listvar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        TxtValidity.Focus();
                        break;

                    case "Product":
                        int RowCount = GrdCT1.RowCount;
                        if ((GrdCT1.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdCT1, FrmView.listvar, 0))
                            {
                                RowCount = GrdCT1.RowCount;
                                GrdCT1.Rows.Add();
                                GrdCT1.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdCT1.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdCT1.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GrdCT1.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdCT1.CurrentCell = GrdCT1.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Product Code is Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdCT1, FrmView.listvar, 0))
                            {
                                GrdCT1.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdCT1.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdCT1.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GrdCT1.CurrentRow.Cells[2].Selected = true;
                                GrdCT1.CurrentCell = GrdCT1.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Product Code is Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdType.Rows.Clear();           
            DataSet DS = new DataSet();
            DS = BL.CT3Entryselect("", "Fill");          
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SINo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SIDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                    
                    GrdCT1.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSWoNo.Clear();
                FillGrid();              
                TxtSWoNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                      //  FrmCT3Entry_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSINo.Text = sps[0];
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        TblCtrlCustomerWO.SelectedTab = Add;                     
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                       // FrmCT3Entry_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.CT3Entrydelete(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSWoNo.Clear();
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSWoNo.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.CT3Entryselect(FrmView.listvar, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SINo"].ToString();
                            GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SIDate"]).ToString("dd/MM/yyyy");                            
                            GrdType.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CT3Entry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CT3Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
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

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CT3Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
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

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlCustomerWO_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {               
                if (TblCtrlCustomerWO.SelectedTab.Text == "Edit")
                {
                    GrdCT1.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdCT1.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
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
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdCT1))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCT3Entry_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdCT1);
                SW.SWRowHeaderNo(GrdCT1);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCT3Entry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCT3Entry_Activated(object sender, EventArgs e)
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

        private void FrmCT3Entry_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, lblhelp, 0);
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
                lblhelp.Visible = false;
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
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii == 8 || ascii == 46)
                {
                    e.Handled = true;
                }
                else
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                e.Handled = true;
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
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCT1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCT1.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdCT1.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (Convert.ToString(GrdCT1.CurrentRow.Cells[0].Value) == "")
                {
                    GrdCT1.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCT1.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdCT1.CurrentRow.Cells[2].ReadOnly = false;
                    GrdCT1.CurrentRow.Cells[4].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                lblhelp1.Visible = false;
                if (GrdCT1.RowCount > 1)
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

        private void GrdCT1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCT1, 0, 13);
                }
                if ((int)e.KeyCode == (int)Keys.F1)
                {
                    if (GrdCT1.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdCT1.RowCount > 1)
                    {
                        SW.STRowDelete(GrdCT1);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCT1.Rows.Insert(GrdCT1.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCT1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdCT1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CT3Entry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCT1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCT1_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCT1);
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
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtValidity.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCT3OrdDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtBearingDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtBearingDate.Text != "")
                {
                    if (TxtBearingDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtBearingDate.Text);
                        TxtBearingDate.Clear();
                        TxtBearingDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBearingDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtBearingDate);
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

        private void TxtBearingRs_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtBearingRs.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Enter(object sender, EventArgs e)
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

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDate);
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

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text != "")
                {
                    string date = TxtDate.Text;
                    DateTime dStDate = Convert.ToDateTime(date);
                    if (SW.AccYeatDateCheck(dStDate) == false)
                    {
                        TxtDate.Clear();
                        TxtDate.Focus();
                    }
                    if (TxtDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDate.Text);
                        TxtDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSINo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSINo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtValidity_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS7, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidity_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtValidity);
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

        private void TxtValidity_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtValidity.Text != "")
                {
                    if (TxtValidity.Text.Length < 10)
                    {
                        SW.IsDate(TxtValidity.Text);
                        TxtValidity.Clear();
                        TxtValidity.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("Validity Date", Convert.ToDateTime(TxtDate.Text), Convert.ToDateTime(TxtValidity.Text), "Date Date") == false)
                        {
                            TxtValidity.Text = "";
                            TxtValidity.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtCT3OrdDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCT3OrdDate);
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
    }
}

