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
    public partial class FrmMeterReadingRateUpdate : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();      
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult;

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

        public FrmMeterReadingRateUpdate()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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
            dt = BL.MeterReadingRate(TxtFromDate.Text, TxtToDate.Text.ToUpper(), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Flagtype, TxtRate.Text);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
              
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
                SW.SWGridColor(FrdMeterReadingRate);
                SW.SWRowHeaderNo(FrdMeterReadingRate);
                SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
             
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               
                FillGrid();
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
                if (TxtFromDate.Text == "")
                {
                    MessageBox.Show("Effective Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtFromDate.Focus();
                }
                if (TxtRate.Text == "")
                {
                    MessageBox.Show("Rate should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtRate.Focus();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            FrdMeterReadingRate.Rows.Clear();            
            DataSet DS = new DataSet();
            DS = BL.SelectMeterReadingRate("Fill", "");
            int row = DS.Tables[0].Rows.Count;
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FrdMeterReadingRate.Rows.Add();
                    FrdMeterReadingRate.Rows[i].Cells[0].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["FromDt"]).ToString("dd/MM/yyyy");
                    if (Convert.ToString(DS.Tables[0].Rows[i]["ToDt"]) == "")
                    {
                        FrdMeterReadingRate.Rows[i].Cells[1].Value = "";
                    }
                    else
                    {
                        FrdMeterReadingRate.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ToDt"]).ToString("dd/MM/yyyy");
                    }
                    FrdMeterReadingRate.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                }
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
            String TariffCode = Convert.ToString(FrdMeterReadingRate.CurrentRow.Cells[0].Value);
            DS = BL.SelectMeterReadingRate("Selectht", TariffCode);
            int row = DS.Tables[0].Rows.Count;
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    TxtFromDate.Text = DS.Tables[0].Rows[i]["FromDt"].ToString();
                    TxtToDate.Text = DS.Tables[0].Rows[i]["ToDt"].ToString();
                    TxtRate.Text = DS.Tables[0].Rows[i]["Rate"].ToString();                   
                    
                }

            }
        }


        private void GrdTariff_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(FrdMeterReadingRate.CurrentRow.Cells[0].Value) != "")
                {                    
                    if (FrdMeterReadingRate.CurrentCell.ColumnIndex == 3)
                    {
                      //  FrmTariff_Activated("", e);
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
                        StrAction = "Update";
                        DisplayHeaderTable("Selectht");                                          
                        SW.SWFormButtonStatus(this, "Update");
                       
                    }
                    else if (FrdMeterReadingRate.CurrentCell.ColumnIndex == 4)
                    {
                      //  FrmTariff_Activated("", e);
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                      
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.MeterReadingRate(Convert.ToString(FrdMeterReadingRate.CurrentRow.Cells[0].Value), "", "", "", "Delete","");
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
                   SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                   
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
                SW.SWRowHeaderNo(FrdMeterReadingRate);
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
                    FrdMeterReadingRate.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectTariff("Select", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            FrdMeterReadingRate.Rows.Add();
                            FrdMeterReadingRate.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TariffCode"].ToString();
                            FrdMeterReadingRate.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["TariffName"].ToString();
                        }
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
               SW.SetFunctionalrights("Maintenance", "Meter Reading Rate Change");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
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
                SW.SWRowHeaderNo(FrdMeterReadingRate);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void TxtRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRate.Text), e);
        }
    }
}