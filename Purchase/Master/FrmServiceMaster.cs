using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Resources;


namespace SWOT_MFG
{
    public partial class FrmServiceMaster : Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        
        public FrmServiceMaster()
        {

            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWLabelColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            LblHelp.Visible = false;
            FillGrid("Fill");
           // AutoStateCode();
           
            TxtServisCode.Focus();
          
        }


      public void Callsearch(string _strOpt)
        {
            SW.ApplicationLog("1/ServisMaster/Callsearch/15");
            switch (_strOpt)
            {
                case "Service":
                    SW.SWComSearch("PurchaseCallSearch", "SERVICEMASTERSERVICE", "Service", "", "", "", "", "", "", "", "", "");
                    break;
                case "HSN":
                    SW.SWComSearch("PurchaseCallSearch", "SERVICEHSN", "HSN", "", "", "", "", "", "", "", "", "");
                    break;
            }
            SW.ApplicationLog("1/ServisMaster/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Service":
                    TxtSServisCode.Text = FrmViewNew.listvar;
                    break;
                case "HSN":
                    TxtTariffCode.Text = FrmViewNew.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        {
            SW.ApplicationLog("1/ServisMaster/InsertCostCategory/15");
            if (StrAction == "Save")
            {
                AutoStateCode();
            }
            dt.Rows.Clear();

            dt = BL.ServisMaster(TxtServisCode.Text, TxtServisName.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
            SW.SWDateNow().ToString(), Type, TxtTariffCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
               // MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                MessageBox.Show("ServiceCode" + " " + TxtServisCode.Text + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Service Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid1();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid1();
                TxtPageNo.Text = "1";
             //   AutoStateCode();
                TxtServisCode.Focus();
                if (GrdServiceMaster.Rows.Count > 1)
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                }
                else
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                }
               
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            SW.ApplicationLog("1/ServisMaster/InsertCostCategory/16");
            
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                Save();
            }
            else
            {
                StrAction = "Update";
                Save();
            }
        }

      public void Save()
     {
            if (SW.ValidateForm(this))
            {
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
      }
           
        private void BtnCancel_Click(object sender, EventArgs e)
        {
                  StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Service Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid1();
                   // AutoStateCode();
                    TxtServisCode.Focus();
                }
        }

        private void AutoStateCode()
        {
            SW.ApplicationLog("1/ServisMaster/AutoStateCode/15");
            //if (StrAction == "Save")
            //{
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from Tbl_Service";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["IncNo"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String OperationCode = TmpInc;
                        TxtServisCode.Text = OperationCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String OperationCode = TmpInc.ToString();
                        TxtServisCode.Text = OperationCode.ToString();
                    }
                }
                SW.SwotConnection().Close();
            //}
            SW.ApplicationLog("1/ServisMaster/AutoStateCode/16");

        }       
     
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
             TxtSServisCode.Clear();
             FillGrid("Fill");          
                  
        }

        private void FillGrid(string Event)
        {
            SW.ApplicationLog("1/ServisMaster/FillGrid/15");

            GrdServiceMaster.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectServisMaster("", "Fill","","","");
            }
            else
            {
                dt = BL.SelectServisMaster(TxtSServisCode.Text, "Select","","","");
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["ServiceCode"].ToString();
                    GrdServiceMaster[i + 1, 2] = dt.Rows[i]["ServiceName"].ToString();

                }

                SW.SWRowHeaderNocomp(GrdServiceMaster);
            }
            SW.ApplicationLog("1/ServisMaster/FillGrid/16");
        }

        private void FillGrid1()
        {
           
            GrdServiceMaster.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
           
                dt = BL.SelectServisMaster("", "Fill1", "",TxtPageNo.Text,CmbPageSize.Text);
          
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["ServiceCode"].ToString();
                    GrdServiceMaster[i + 1, 2] = dt.Rows[i]["ServiceName"].ToString();
                }
            }
        }

        private void FrmCostCategory_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }   

        private void TxtTDSCode_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }          
        }

        private void TxtTDSCode_KeyPress(object sender, KeyPressEventArgs e)
        {            
                if (StrAction == "Update")
                {
                    e.Handled = true;
                }          
        }

        private void GrdServiceMaster_Click(object sender, EventArgs e)
        {
            if (GrdServiceMaster.MouseRow > 0)
            {
                int selectedRow = GrdServiceMaster.Row;
                if (GrdServiceMaster.ColSel == 3)
                {
                    SW.ApplicationLog("1/ServisMaster/Update/15");
                    SW.SetFunctionalrights("Purchase", "Service Master");
                    StrAction = "Update";
                    TxtServisCode.Text = Convert.ToString(GrdServiceMaster[selectedRow, 1]);
                    TxtServisName.Text = Convert.ToString(GrdServiceMaster[selectedRow, 2]);
                    TxtTariffCode.Text = SW.SWGet_Name("HsnNo", "Tbl_Service", "ServiceCode", TxtServisCode.Text);
                    SW.SWFormButtonStatus(this, "Update");
                    GrdServiceMaster.Col = 1;
                    SW.ApplicationLog("1/ServisMaster/Update/16");
                }
                else if (GrdServiceMaster.ColSel == 4)
                {
                    SW.ApplicationLog("1/ServisMaster/delete/15");
                    SW.SetFunctionalrights("Purchase", "Service Master");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allowed", CompanyName);
                        return;
                    }
                    GrdServiceMaster.Col = 1;
                    if (SW.ChkReverseData("This Service Code", "Tbl_ServicePODt", "ServiceCode", Convert.ToString(GrdServiceMaster[selectedRow, 1]), "", "", "Service PO"))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectServisMaster(Convert.ToString(GrdServiceMaster[selectedRow, 1]), "Delete", MdlAuto.StrUserName, "", "");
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
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            CmbPageSize.SelectedIndex = 0;
                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            FillGrid1();
                            TxtPageNo.Text = "1";
                            // AutoStateCode();                               
                        }
                    }
                    SW.ApplicationLog("1/ServisMaster/delete/16");
                }
            }
        }
            
        

  private void FrmServiceMaster_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }


       private void FrmServisMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
               SW.FormClosing(e);
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Service Master");
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
           
          
        }

        private void FrmServisMaster_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmServisMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Service Master");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            FillGrid1();
            TxtPageNo.Text = "1";

        }
       
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectServisMaster("", "Fill","","","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }
        private void TxtSServisCode_DoubleClick(object sender, EventArgs e)
        {          
                Callsearch("Service");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
                FrmV.ShowDialog(this);           
        }

        private void TxtSServisCode_Enter(object sender, EventArgs e)
        {            
                LblHelp.Visible = true;           
        }

        private void TxtSServisCode_KeyDown(object sender, KeyEventArgs e)
        {           
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Service");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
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

        private void TxtSServisCode_KeyPress(object sender, KeyPressEventArgs e)
        {           
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Service");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;          
        }

        private void TxtSServisCode_Leave(object sender, EventArgs e)
        {           
                LblHelp.Visible = false;            
            
        }

        private void TxtSServisCode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtServisName_Leave(object sender, EventArgs e)
        {

            SW.TextValidate(TxtServisName, 3, 200, "Service Name");
           
        }

       

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid1();
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
                TxtPageNo.Text = "1";
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }           
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
              
        }

      

        private void TxtServisName_Validated(object sender, EventArgs e)
        {
              if (TxtServisName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Service", "ServiceName", TxtServisName.Text) == false)
                        {
                            TxtServisName.Text = "";
                            TxtServisName.Focus();
                        }
                    }
                }
          }

        private void TxtServisName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
            SW.SpaceValidate(TxtServisName, e);
            //SW.charValidate(TxtServisName, e);
        }

       

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid1();
            TxtPageNo_Validated("", e);
            TxtSServisCode.Clear();
            TxtSServisCode.Focus();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            FillGrid("Select");
        }

        private void TxtTariffCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HSN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
            FrmV.ShowDialog(this);
        }

        private void TxtTariffCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;  
        }

        private void TxtTariffCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("HSN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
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

        private void TxtTariffCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("HSN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Service");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;  
        }

        private void TxtTariffCode_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;  
        }

      
    }
}
