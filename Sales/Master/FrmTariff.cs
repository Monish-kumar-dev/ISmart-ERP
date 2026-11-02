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
    public partial class FrmTariff : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();      
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult;
        int IncNo, RowCount = 1;
        DataTable DtData1 = new DataTable();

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

        public FrmTariff()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {               
                switch (_strOpt)
                {
                    case "Tariff":
                        SW.SWComSearch("select distinct TariffCode,TariffName from Tbl_Tariff", "Tariff", "TariffCode", "TariffName", this, "", "Tariff/HSN No", "Tariff/HSN Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Tax":
                        SW.SWComSearch("select TaxCode,Description,percentage from Tbl_TaxMaster", "Tax", "TaxCode", "Description", this, "", "Tax Code", "Tax Description", "Asc", "percentage", "Percentage", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Tariff":
                        TxtSTriffNo.Text = FrmView.listvar;                      
                        break;
                    case "Tax":
                        //TxtTaxCode.Text = FrmView.listvar;
                        //TxtDec.Text = FrmView.ListSubVar;
                        //TxtTaxper.Text = FrmView.ListSubVar1;

                        RowCount = GrdHsn.RowCount;
                        if ((GrdHsn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdHsn, FrmView.listvar, 0))
                            {
                                RowCount = GrdHsn.RowCount;
                                GrdHsn.Rows.Add();
                                GrdHsn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdHsn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar1;

                            }
                            else
                            {
                                MessageBox.Show("This Discount Already Exist", SW.strCompanyName);
                                return;

                            }

                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdHsn, FrmView.listvar, 0))
                            {
                                GrdHsn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdHsn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar1;

                            }
                            else
                            {
                                MessageBox.Show("This Discount Already Exist", SW.strCompanyName);
                                return;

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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTariff(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTariff(StrFlagtype);
            }
        }

        private void InsertTariff(string Flagtype)
        {
            DataTable DtAllocate1 = new DataTable();
            DataTable DtData = new DataTable();
            DataRow DRow;

            DtData.Columns.Add(new DataColumn("TariffCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("TaxCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("TaxPer", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
          

            for (int i = 0; i < GrdHsn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TariffCode"] = TxtTariffCode.Text;
                DRow["TaxCode"] = Convert.ToString(GrdHsn.Rows[i].Cells[0].Value);
                DRow["TaxPer"] = GrdHsn.Rows[i].Cells[1].Value;
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate1 = DtData;
            }


            //dt = BL.InsertTariff(TxtTariffCode.Text, TxtTariffName.Text.ToUpper(), SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            //    Flagtype, TxtTaxCode.Text);
            dt = BL.InsertTariff(TxtTariffCode.Text, TxtTariffName.Text.ToUpper(), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Flagtype, DtAllocate1);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Tariff");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtTariffCode.Focus();
                GrdHsn.Rows.Clear();
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FrmTariff_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdTariff);
                SW.SWRowHeaderNo(GrdTariff);
                SW.SWGridColor(GrdHsn);
                SW.SWRowHeaderNo(GrdHsn);
                SW.SetFunctionalrights("Marketing", "Tariff");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtTariffCode.Focus();
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void FrmTariff_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }      

        private void TxtTariffCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTariffCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_Tariff", "TariffCode", TxtTariffCode.Text) == false)
                        {
                            TxtTariffCode.Text = "";
                            TxtTariffCode.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    


       

        private void FillGrid()
        {
            GrdTariff.Rows.Clear();            
            DataSet DS = new DataSet();
            DS = BL.SelectTariff("Fill", "");
            int row = DS.Tables[0].Rows.Count;
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < row; i++)
                {                   
                    GrdTariff.Rows.Add();
                    GrdTariff.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TariffCode"].ToString();
                    GrdTariff.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["TariffName"].ToString();
                }
                SW.SWRowHeaderNo(GrdTariff);

            }                   
        }

        private void FrmTariff_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
               // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Tariff Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
               // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Tariff Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
        public void DisplayHeaderTable(String Flagtype)
        {
            DataSet DS = new DataSet();           
            String TariffCode = Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value);
            DS = BL.SelectTariff("Selectht", TariffCode);
            int row = DS.Tables[0].Rows.Count;
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    TxtTariffCode.Text = DS.Tables[0].Rows[i]["TariffCode"].ToString();
                    TxtTariffName.Text = DS.Tables[0].Rows[i]["TariffName"].ToString();
                    //TxtTaxCode.Text = DS.Tables[0].Rows[i]["Taxcode"].ToString();                   
                    //TxtDec.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "Taxcode", TxtTaxCode.Text);
                    //TxtTaxper.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "Taxcode", TxtTaxCode.Text);
                }

            }
        }


        public void DisplayDtTable(String TariffCode)
        {
            //DataSet DS = new DataSet();           
            //String TariffCode = Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value);
            //DS = BL.SelectTariff("SelectDt", TariffCode);
            //int row = DS.Tables[0].Rows.Count;
            //if (DS.Tables[0].Rows.Count > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        TxtTariffCode.Text = DS.Tables[0].Rows[i]["TariffCode"].ToString();
            //        TxtTariffName.Text = DS.Tables[0].Rows[i]["TariffName"].ToString();
            //        //TxtTaxCode.Text = DS.Tables[0].Rows[i]["Taxcode"].ToString();                   
            //        //TxtDec.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "Taxcode", TxtTaxCode.Text);
            //        //TxtTaxper.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "Taxcode", TxtTaxCode.Text);
            //    }

            //}

             DataSet DS = new DataSet();
             DS = BL.SelectTariff("SelectDt", TariffCode);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdHsn.Rows.Add();

                        GrdHsn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["Taxcode"].ToString();
                        GrdHsn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["TaxPer"].ToString();
                    
                    }
                    SW.SWRowHeaderNo(GrdHsn);

                }

        }

        private void GrdTariff_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
           
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSTriffNo.Clear();
                FillGrid();
                TxtSTriffNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Tariff");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtTariffCode.Focus();
                    FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTariff_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTariff);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTriffNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTriffNo.Text != "")
                {
                    GrdTariff.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectTariff("Select", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdTariff.Rows.Add();
                            GrdTariff.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TariffCode"].ToString();
                            GrdTariff.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["TariffName"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdTariff);

                    }                                
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTariff_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Marketing", "Tariff");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {               
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTariffCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtTariffCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_Tariff", "TariffCode", TxtTariffCode.Text) == false)
                        {
                            TxtTariffCode.Text = "";
                            TxtTariffCode.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void TxtTariffCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtTariffCode.ReadOnly = false;
                }
                else
                {
                    TxtTariffCode.ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTariff_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTariff);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDec_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Tax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDec_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Tax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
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

        private void TxtDec_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Tax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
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

        private void LblTariffNo_Click(object sender, EventArgs e)
        {

        }

        private void BtnSubmit1_Click(object sender, EventArgs e)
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
                if (TxtTariffCode.Text == "")
                {
                    MessageBox.Show("Tariff Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtTariffCode.Focus();
                }
                if (GrdHsn.RowCount ==1)
               {
                    MessageBox.Show("Tax Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                   
                    GrdHsn.Focus();
                   return ;
                }

                else
                {
                    //if (SW.ChkReverseData("This Tariff", "Tbl_ItemHd", "TariffNo", Convert.ToString(TxtTariffCode.Text), "", "", "Item Master"))
                    //{
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                   // }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTariff_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdTariff.CurrentCell.ColumnIndex == 2)
                    {
                        //  FrmTariff_Activated("", e);
                        SW.SetFunctionalrights("Marketing", "Tariff");
                        StrAction = "Update";
                        DisplayHeaderTable("Selectht");

                        DisplayDtTable(Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value));
                        tabAdd.SelectedTab = Add;
                      
                        SW.SWFormButtonStatus(this, "Update");
                        TxtTariffName.Focus();
                    }
                    else if (GrdTariff.CurrentCell.ColumnIndex == 3)
                    {
                        //  FrmTariff_Activated("", e);
                        SW.SetFunctionalrights("Marketing", "Tariff");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Tariff No", "Tbl_ItemHd", "TariffNo", Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value), "", "", "Item Master"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.InsertTariff(Convert.ToString(GrdTariff.CurrentRow.Cells[0].Value), "", "", "", "Delete", dt);

                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    SW.SWCntrlsClear(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Edit1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabAdd.SelectedTab.Text == "Edit")
                {
                   
                    GrdHsn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                   

                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        GrdHsn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                    
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                      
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

        private void GrdHsn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Callsearch("Tax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdHsn_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("Tax");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
            //        FrmV.ShowDialog(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdHsn, 0, 13);
                }
          
           
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdHsn.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtTariffCode.Text != "")
                        {
                            Callsearch("Tax");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Invoice No should not be empty", SW.strCompanyName);
                        }
                    }
                  

                }


               

                if (e.KeyCode == Keys.F2)
                {
                    if (GrdHsn.RowCount > 1)
                    {
                        String TaxCode;
                        TaxCode = Convert.ToString(GrdHsn.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GrdHsn);
                        InnerDataDelMainSl(DtData1, TaxCode);
                       
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdHsn.Rows.Insert(GrdHsn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdHsn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }



        }

        private void InnerDataDelMainSl(DataTable dt, string TaxCode)
        {
            try
            {
                string TariffCode1 = TxtTariffCode.Text;
                int j = 0;
                j = dt.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData1.Rows[j - 1]["TariffCode"].ToString() == TariffCode1 && DtData1.Rows[j - 1]["Taxcode"].ToString() == Convert.ToString(TaxCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void GrdHsn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Tax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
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

        private void TxtSTriffNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Tariff");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTriffNo_Enter_1(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTriffNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Tariff");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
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

        private void TxtSTriffNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Tariff");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Tariff");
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

        private void TxtSTriffNo_Leave_1(object sender, EventArgs e)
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

        private void TxtSTriffNo_TextChanged_1(object sender, EventArgs e)
        {

            try
            {
                if (TxtSTriffNo.Text != "")
                {
                    GrdTariff.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectTariff("Select", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdTariff.Rows.Add();
                            GrdTariff.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TariffCode"].ToString();
                            GrdTariff.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["TariffName"].ToString();
                        }
                    }
                    SW.SWRowHeaderNo(GrdTariff);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Tariff");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtTariffCode.Focus();
                    GrdHsn.Rows.Clear();
                    FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {

        }

       

    }
}