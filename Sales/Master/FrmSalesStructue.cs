using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Reflection;
using System.Resources;
using C1.Win.C1FlexGrid;
using System.Collections;
using C1.Win.C1List;
using ControlExplorer;
namespace SWOT_MFG
{
    public partial class FrmSalesStructue : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable PageDt = new DataTable();
        SqlConnection con;
        int PopRow=1;
        private ArrayList properties = null;
         int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FrmSalesStructue()
        {
            
            InitializeComponent();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWLabelColor(this);
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            txtSalesStrNo.Focus();
            ChkRevision.Checked = false;
            TxtRevisionNo.Visible = false;
            TxtRevisionDate.Visible = false;
            FillGrid("FillGrid");
            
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


        private void FrmSalesStructue_Load(object sender, EventArgs e)
        {
          
            SW.SWRowHeaderNocomp(FlxGrdSalesStr);
            FlxGrdSalesStr.Rows.Count = 2;
            SW.SWFormColor(this);
            txtSalesStrNo.Focus();
            ChkRevision.Visible=false;
            GrpRev.Visible = false;
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            FillGrid("FillGrid");
            TxtPageNo.Text = "1";
            comboste();
            CmbState.Items.Add("SELECT");
            CmbState.SelectedIndex = 0;
             
        }

        private void CodeGen()
        {

             _intIncNo = SW.SWGetMaxCode("SalesStructurehd", "IncNo", "", "", "", "");
               TxtInc.Text = Convert.ToString(_intIncNo);
                txtSalesStrNo.Text = "SS" +Convert.ToString(string.Format("{0:D5}", _intIncNo));

         }
     

        private void FillGrid(string Event)
        {
            FlxGrdEditSalesStr.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid")
            {
                dt = BL.Selectsalesstructure("", 0, "FillGrid", "", "","",CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "TextChanged")
            {
                dt = BL.Selectsalesstructure(TxtSSalesstructNo.Text, 0, "TextChanged", "", "", "","","");
            }
            else if (Event == "Fill")
            {
                dt = BL.Selectsalesstructure("", 0, "Fill", "", "", "", "", "");
            }

            FillData(dt);
          
            
        }


        private void FillData(DataTable dt)
        {

            FlxGrdEditSalesStr.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdEditSalesStr.Rows.Add();
                    FlxGrdEditSalesStr[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    FlxGrdEditSalesStr[i + 1, 1] = dt.Rows[i]["SalesStructureNo"].ToString();
                    FlxGrdEditSalesStr[i + 1, 2] = dt.Rows[i]["StateName"].ToString();
                    FlxGrdEditSalesStr[i + 1, 3] = dt.Rows[i]["RevisionNo"].ToString();
                    FlxGrdEditSalesStr[i + 1, 6] = dt.Rows[i]["IncNo"].ToString(); 
                  
                }
               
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {

            if (BtnSubmit.Text == "&Submit")
            {

                if (!SW.ChkRepeatData("SalesStructurehd", "StateName", CmbState.Text) == true)
                {
                    return;
                   
                }
                CodeGen();
            }
              
            
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            dt.Rows.Clear();  
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SalesStructureNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Level", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReportTo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < FlxGrdSalesStr.Rows.Count-1 ; i++)
            {
                DRow = DtData.NewRow();
                DRow["SalesStructureNo"] = txtSalesStrNo.Text;
                DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalesStr[i+1, 1]);
                DRow["Level"] = Convert.ToString(FlxGrdSalesStr[i+1, 5]);
                DRow["ReportTo"] = Convert.ToString(FlxGrdSalesStr[i + 1, 8]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (dt.Rows.Count == 0)
            {
                string flag = "";
                if (ChkRevision.Checked == true)
                {
                    flag = "1";
                }
                else
                {
                    flag = "0";
                }



                DtInsert = BL.Salesstructure(txtSalesStrNo.Text, CmbState.Text, flag, TxtRevisionNo.Text, TxtRevisionDate.Text, TxtInc.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, Type);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Sales Structure No" + " " + txtSalesStrNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    txtSalesStrNo.Focus();
                    ChkRevision.Checked = false;
                    TxtRevisionNo.Visible = false;
                    TxtRevisionDate.Visible = false;
                    FlxGrdSalesStr.Rows.Count = 1;
                    FlxGrdSalesStr.Rows.Count = 2;
                    GrpRev.Visible = false;
                    FillGrid("FillGrid");
                    comboste();
                    CmbState.Enabled = true;
                    CmbState.Items.Add("SELECT");
                    CmbState.SelectedIndex = 0;
                    BtnSubmit.Enabled = true;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
               
                switch (_strOpt)
                {

                    case "Employee":
                        SW.SWComSearch("Marketcallsearch1", "SalesStructEmp", "Employee","", "", "", "", "", "", "", "", "");
                       break;
                    case "StructureNo":
                       SW.SWComSearch("Marketcallsearch1", "SalesStructNo", "StructureNo", "", "", "", "", "", "", "", "", "");
                       break;
                    case "ReportTo":
                       SW.SWComSearch("Marketcallsearch1", "ReportTo", "ReportTo", "", "", "", "", "", "", "", "", "");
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
                    case "StructureNo":
                        TxtSSalesstructNo.Text = FrmViewNew.listvar;
                        break;

                    case "Employee":
                        int CurRow = FlxGrdSalesStr.RowSel;
                        if (SW.SWFlexGridCheckReapted(FlxGrdSalesStr, FrmViewNew.listvar, 1))
                        {
                            FlxGrdSalesStr[CurRow, 1] = FrmViewNew.listvar;
                            FlxGrdSalesStr[CurRow, 2] = FrmViewNew.ListSubVar;
                            FlxGrdSalesStr[CurRow, 3] = FrmViewNew.ListSubVar1;
                            FlxGrdSalesStr[CurRow, 4] = FrmViewNew.ListSubVar2;
                            FlxGrdSalesStr.Col = 5;
                        }
                        else
                        {
                            MessageBox.Show("This Employee Code Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdSalesStr);
                        break;

                    case "ReportTo":
                        int CurRow1 = FlxGrdSalesStr.RowSel;
                        FlxGrdSalesStr[CurRow1, 6] = FrmViewNew.listvar;
                        break;
                   }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

     
        
        public void DisplayDt(String SalesStructno)
        {
           
                DataTable DT = new DataTable();
                DT = BL.Selectsalesstructure(SalesStructno,0, "SelectDt", "","", "", "","");
                FlxGrdSalesStr.Rows.Count=1;
               if (DT.Rows.Count > 0)
              {
               
                for (int i = 0; i < DT.Rows.Count ; i++)
                {
                         FlxGrdSalesStr.Rows.Add();
                         FlxGrdSalesStr[i + 1, 1] = DT.Rows[i]["EmployeeCode"].ToString();
                         FlxGrdSalesStr[i + 1, 2] = DT.Rows[i]["EmployeeName"].ToString();
                         string DesignationCode = DT.Rows[i]["DesignationCode"].ToString();
                         FlxGrdSalesStr[i + 1, 3] = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", DesignationCode);
                         string departCode = DT.Rows[i]["DepartmentCode"].ToString();
                         FlxGrdSalesStr[i + 1, 4] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", departCode);
                         FlxGrdSalesStr[i+1, 5] = DT.Rows[i]["level"].ToString();
                         FlxGrdSalesStr[i + 1, 8] = DT.Rows[i]["ReportTo"].ToString();
                         FlxGrdSalesStr[i + 1, 7] = SW.SWGet_Name("RoleLevel", "SaleHireachy", "RoleName", DT.Rows[i]["level"].ToString());
                         FlxGrdSalesStr[i + 1, 6] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DT.Rows[i]["ReportTo"].ToString());

                }
                SW.SWRowHeaderNocomp(FlxGrdSalesStr);
                }
             
           
        }

       
   
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
           
         e.Handled = true;
            
        }

      
      



        private void FrmSalesStructue_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSalesStructue_FormClosing(object sender, FormClosingEventArgs e)
        {
          
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
           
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
                    if (ChkRevision.Checked == true)
                    {
                        StrAction = "Update";
                        Save();
                    }
                    else
                    {
                        MessageBox.Show("Please Check The Revision:");
                    }
                }
        }

  
        private void Save()
         
        {

            if (CmbState.Text == "SELECT")
            {
                MessageBox.Show("State Should Not be Empty",SW.strCompanyName);
                return;
            }
            if ((SW.ValidateForm(this))  && (SW.SWFlxGridValidate(FlxGrdSalesStr)))
                    {

                        if (ChkRevision.Checked == false)
                        {
                            if(BtnSubmit.Text=="&Update")
                            {
                            if (ChkInnerQtyLinqStoreStock() == false)
                            {
                                return;
                            }
                            }
                            //if (SW.ChkReverseData("This Item", "SupGrnDt", "ItemCode", txtMainItemCode.Text, "", "", "Goods Receipt Note(Supplier)") == true)
                            //{
                           if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            
                           // }
                           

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

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                FlxGrdSalesStr.Rows.Count = 1;
                ChkRevision.Checked = false;
                TxtRevisionNo.Visible = false;
                TxtRevisionDate.Visible = false;
                txtSalesStrNo.Focus();
                GrpRev.Visible = false;
                FlxGrdSalesStr.Rows.Count = 2;
                comboste();
                CmbState.Enabled = true;
                CmbState.Items.Add("SELECT");
                CmbState.SelectedIndex = 0;
                BtnSubmit.Enabled = true;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            }
       }

        private void cancel()
        {
           
                SW.SWCntrlsClear(this);
                FlxGrdSalesStr.Rows.Count = 1;
                ChkRevision.Checked = false;
                TxtRevisionNo.Visible = false;
                TxtRevisionDate.Visible = false;
                txtSalesStrNo.Focus();
                GrpRev.Visible = false;
                FlxGrdSalesStr.Rows.Count = 2;
                comboste();
                CmbState.Enabled = true;
                CmbState.Items.Add("SELECT");
                CmbState.SelectedIndex = 0;
                BtnSubmit.Enabled = true;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            
        }

        private void FrmSalesStructue_Activated(object sender, EventArgs e)
      {
            
       MdlAuto.StrDelete = "1";
       MdlAuto.StrUpate = "1";
     }

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {

                Callsearch("StructureNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
                FrmV.ShowDialog(this);
            
           
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
           
                LblHelp2.Visible = true;
           
        }

        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("StructureNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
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

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("StructureNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
           
        

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
          
                LblHelp2.Visible = false;
           
        }

         private void BtnShowAll_Click(object sender, EventArgs e)
        {
           
                TxtSSalesstructNo.Clear();
                FillGrid("Fill");
                TxtSSalesstructNo.Focus();
          }

       

      

        private void TbCtrlSuppMatMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSuppMatMap.SelectedTab.Text == "Add")
            {
                if (StrAction == "Update")
                {
                    GrpRev.Visible = true;

                }
                if (StrAction != "Update")
                {
                    BtnSubmit.Enabled = true;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }

            }           
             if (TbCtrlSuppMatMap.SelectedTab.Text == "Edit")
                {
                    FillGrid("FillGrid");
                    if (Convert.ToDouble(FlxGrdEditSalesStr.Rows.Count) > 1)
                    {
                        TxtSSalesstructNo.Clear();
                        TxtPageNo.ReadOnly = false;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        FillGrid("FillGrid");
                    }
                    else
                    { 
                        TxtPageNo.ReadOnly = true;
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FillGrid("FillGrid");
                    }                                
                }
                else
                {
                   
                        //FlxGrdSalesStr.Rows.Count = 1;
                        //SW.SWCntrlsClear(this); 
                        //StrAction = "Save";
                        //BtnSubmit.Text = "&Submit";
                        //FlxGrdSalesStr.Rows.Add();
                        //CmbState.Items.Add("SELECT");
                        //CmbState.SelectedIndex = 0;
                        //if (BtnSubmit.Text == "&Update")
                        //{
                        //    CmbState.Enabled = false;
                        //}
                        //else
                        //{
                        //    CmbState.Enabled = true;
                        //}
                    
                }  
        }

      

        private void ChkRevision_CheckedChanged(object sender, EventArgs e)
        {
                if (StrAction == "Update")
                {
                   if (ChkRevision.Checked == true)
                      {
                        lblEffectiveDt.Visible = true;
                        LblRevisionNo.Visible = true;
                        TxtRevisionNo.Visible = true;
                        TxtRevisionDate.Visible = true;
                        int count = 0;
                        DataTable dt = new DataTable();
                        dt = BL.Selectsalesstructure(txtSalesStrNo.Text, 0, "SelectRev", "", "", "", "", "");
                        if (dt.Rows[0]["RevNo"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(dt.Rows[0]["RevNo"].ToString());
                            count += 1;
                        }
                        TxtRevisionNo.Text = count.ToString();
                        TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        lblEffectiveDt.Visible = false;
                        LblRevisionNo.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        TxtRevisionNo.Clear();
                        TxtRevisionDate.Clear();
                    }
                }
                        
        }

     
        private void FlxGrdSalesStr_Enter(object sender, EventArgs e)
        {
            if (FlxGrdSalesStr.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            //LblRowIns.Visible = true;
            if (FlxGrdSalesStr.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            LblRowIns.Visible = true;
        }

        private void FlxGrdSalesStr_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (FlxGrdSalesStr.ColSel == 1)
                            {
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
                            FrmV.ShowDialog(this);
                            }
                            if (FlxGrdSalesStr.ColSel == 6)
                            {
                                GridData();
                            }
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            //  e.Handled = true;
                        }
                    }
                    //  e.Handled = tr               
               
                if (e.KeyCode == Keys.F2)
                {
                    if (FlxGrdSalesStr.Rows.Count > 1)
                    {
                        SW.C1RowDelete(FlxGrdSalesStr);
                        SW.SWRowHeaderNocomp(FlxGrdSalesStr);
                    }
                }
                if (FlxGrdSalesStr.ColSel == 5)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlxGrdSalesStr.RowSel;
                        int Col = FlxGrdSalesStr.ColSel;

                        FlxGrdSalesStr.Clear(ClearFlags.Content, Row, Col);

                    }
                }


                if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlxGrdSalesStr);
                    SW.SWRowHeaderNocomp(FlxGrdSalesStr);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxGrdSalesStr, FlxGrdSalesStr.Cols.Count, 13);
                    SW.SWRowHeaderNocomp(FlxGrdSalesStr);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlxGrdSalesStr_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxGrdSalesStr.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
                    FrmV.ShowDialog(this);
                }

            }
            if (FlxGrdSalesStr.ColSel == 6)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    GridData();
                }
            }
            
        }

        private void FlxGrdSalesStr_Leave(object sender, EventArgs e)
        {
            if (FlxGrdSalesStr.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            LblRowIns.Visible = false;
            if (FlxGrdSalesStr.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
        }

        private void FlxGrdEditSalesStr_Click(object sender, EventArgs e)
        {
            if (FlxGrdEditSalesStr.MouseRow > 0)
            {
                int selectedRow = FlxGrdEditSalesStr.Row;
                if (selectedRow >= 1)
                {
                    if (Convert.ToString(FlxGrdEditSalesStr[selectedRow, 1]) != "")
                    {
                       // FrmSalesStructue_Activated("", e);
                        if (FlxGrdEditSalesStr.ColSel == 4)
                        {
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            if (BtnSubmit.Text == "&Update")
                            {
                                CmbState.Enabled = false;
                            }
                            txtSalesStrNo.Text = Convert.ToString(FlxGrdEditSalesStr[selectedRow, 1]);
                            TxtInc.Text = Convert.ToString(FlxGrdEditSalesStr[selectedRow, 6]);
                            DataTable dt = new DataTable();
                            dt = BL.Selectsalesstructure(FlxGrdEditSalesStr[selectedRow, 1].ToString(), 0, "EditComboState", "", "", "", "", "");
                          
                            if (dt.Rows.Count > 0)
                            {
                                comboste();
                                CmbState.Text = dt.Rows[0]["StateName"].ToString(); 
                            }
                            DisplayDt(Convert.ToString(FlxGrdEditSalesStr[selectedRow, 1]));
                            
                            txtSalesStrNo.Focus();
                            if (txtSalesStrNo.Text != "")
                            {
                                ChkRevision.Visible = true;
                            }
                            TbCtrlSuppMatMap.SelectedTab = Add;
                          
                            FlxGrdEditSalesStr.Col = 1;
                           
                        }
                        else if (FlxGrdEditSalesStr.ColSel == 5)
                        {

                            //FrmSalesStructue_Activated("", e);
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;
                            }
                            FlxGrdEditSalesStr.Col = 1;
                            //if (SW.ChkReverseData("This Item", "SupGrnDt", "ItemCode", Convert.ToString(GridFItemmat[selectedRow, 1]), "", "", "Goods Receipt Note(Supplier)")==true)
                            //{
                          
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.Selectsalesstructure(Convert.ToString(FlxGrdEditSalesStr[selectedRow, 1]),0, "Delete", MdlAuto.StrUserName, "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Sales Structure No" + " " + Convert.ToString(FlxGrdEditSalesStr[selectedRow, 1]) + " " + "" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSalesstructNo.Clear();
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    txtSalesStrNo.Focus();
                                    CmbState.Enabled = true;
                                    GrpRev.Visible = false;
                                    comboste();
                                    CmbState.SelectedIndex = 0;
                                    FlxGrdSalesStr.Rows.Count = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid("FillGrid");
                                    TxtPageNo.Text = "1";
                                    FlxGrdSalesStr.Rows.Count = 2;
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                if (FlxGrdEditSalesStr.Rows.Count > 1)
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
                        }
                    }
                 
                }
            }

        }

      

       

        private void FlxGrdSalesStr_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlxGrdSalesStr.MouseRow != 0 && FlxGrdSalesStr.MouseCol != 0)
            {
                if (CmbState.Text != "")
                {
                    if (FlxGrdSalesStr.ColSel == 1)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesStructure");
                        FrmV.ShowDialog(this);
                    }
                    if (FlxGrdSalesStr.ColSel == 6)
                    {
                        GridData();
                    }
                   
                }

                if (FlxGrdSalesStr.ColSel == 5)
                {
                    ComboFill();
                }
            }
       }

       

       

     

        private void button1_Click(object sender, EventArgs e)
        {
            if (TxtSSalesstructNo.Text != "")
            {
                FillGrid("TextChanged");
            }
        }

       

     private void CmbState_Enter(object sender, EventArgs e)
        {
            comboste();
            CmbState.SelectedIndex = 0;
        }

     private void comboste()
     {
         DataTable dt = new DataTable();
         CmbState.Items.Clear();
         int i = 0;
         if (BtnSubmit.Text == "&Submit")
         {
             dt = BL.Selectsalesstructure("", 0, "ComboState", "", "", "", "", "");
         }
         else
         {
             dt = BL.Selectsalesstructure("", 0, "UpdateComboState", "", "", "", "", "");
         }
         CmbState.Items.Add("SELECT");
         if (dt.Rows.Count > 0)
         {
             while (i < dt.Rows.Count)
             {
                 CmbState.Items.Add(dt.Rows[i]["StateName"]);
                 i++;
             }
         }
     }

        private void ComboFill()
        {
          
            //String Para = "";
            //DataTable Dt = new DataTable();
            //Dt = BL.Selectsalesstructure("",0, "Selectlevel", "", "", "", "", "");
            //int row = Dt.Rows.Count;
            //if (Dt.Rows.Count > 0)
            //{
            //    int i = 0;

            //    while (i < Dt.Rows.Count)
            //    {
            //        if (Para == "")
            //        {
            //            Para = Dt.Rows[i]["RoleName"].ToString();
            //        }
            //        else
            //        {
            //            Para = Para + "|" + Dt.Rows[i]["RoleName"].ToString();
            //        }

            //        i++;
            //    }
            //    if (FlxGrdSalesStr.ColSel == 5)
            //    {
            //        Column comboCol = FlxGrdSalesStr.Cols[5];
            //        comboCol.ComboList = Para;
            //        SW.SWRowHeaderNocomp(FlxGrdSalesStr);

            //    }
            //}
            //else
            //{
            //    for (int i = 0; i < FlxGrdSalesStr.Rows.Count - 1; i++)
            //    {
            //        if (FlxGrdSalesStr.ColSel == 5)
            //        {
                       
            //        }
            //    }
            //}

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

      

        private void FlxGrdSalesStr_Click(object sender, EventArgs e)
        {
            ComboFill();
        }

        //*** Pagination ****////start////

        private void CalculateTotalPages(int PageSize)
        {
            try
            {

                PageDt = BL.Selectsalesstructure("", 0, "Fill", "", "", "", "", "");
                int rowCount = PageDt.Rows.Count;
                this.TotalPage = rowCount / PageSize;
                if (rowCount % PageSize > 0) // if remainder is more than  zero 
                {
                    this.TotalPage += 1;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdEditSalesStr.Rows.Count > 1)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlxGrdEditSalesStr.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlxGrdEditSalesStr.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }

            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                this.CurrentPageIndex = 1;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                if (this.TotalPage > 0)
                {
                    TxtPageNo.Text = "1";
                }
                FillGrid("FillGrid");
                TxtPageNo_Validated("", e);
                FlxGrdEditSalesStr.Focus();
                TxtPageNo.Text = "1";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void FlxGrdSalesStr_BeforeEdit(object sender, RowColEventArgs e)
        {
            String Para = "";
            DataTable Dt = new DataTable();
            Dt = BL.Selectsalesstructure("", 0, "Selectlevel", "", "", "", "", "");
            int row = Dt.Rows.Count;
            if (Dt.Rows.Count > 0)
            {
                int i = 0;

                while (i < Dt.Rows.Count)
                {
                    if (Para == "")
                    {
                        Para = Dt.Rows[i]["RoleName"].ToString();
                    }
                    else
                    {
                        Para = Para + "|" + Dt.Rows[i]["RoleName"].ToString();
                    }

                    i++;
                }
                if (FlxGrdSalesStr.ColSel == 5)
                {
                    Column comboCol = FlxGrdSalesStr.Cols[5];
                    comboCol.ComboList = Para;
                    SW.SWRowHeaderNocomp(FlxGrdSalesStr);

                }
            }
            else
            {
                for (int i = 0; i < FlxGrdSalesStr.Rows.Count - 1; i++)
                {
                    if (FlxGrdSalesStr.ColSel == 5)
                    {
                        e.Cancel = true;
                    }
                }
            }
        }



        private bool ChkInnerQtyLinqStoreStock()
        {
           

                bool ChkQty = true;
                DataTable DTMain = new DataTable();
                DataTable DBData = new DataTable();
                DataTable DBData1 = new DataTable();
                DataRow DRow1;
                DataRow DRow;
                DBData1.Columns.Add(new DataColumn("StructureNo", typeof(string)));
                DBData1.Columns.Add(new DataColumn("StateName", typeof(string)));
                DRow = DBData1.NewRow();
                DRow["StructureNo"] = txtSalesStrNo.Text;
                DRow["StateName"] = CmbState.Text;
                DBData1.Rows.Add(DRow);
                DTMain.Columns.Add(new DataColumn("SalesStructureNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("StateName", typeof(string)));
                DBData = BL.Selectsalesstructure(txtSalesStrNo.Text, 0, "CheckSalesStructNo", "", "", CmbState.Text, "", "");
                if (DBData.Rows.Count > 0)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["SalesStructureNo"] = DBData.Rows[0]["SalesStructureNo"].ToString();
                    DRow1["StateName"] = DBData.Rows[0]["StateName"].ToString();
                    DTMain.Rows.Add(DRow1);
                    DBData.Rows.Clear();
                }
                if (DTMain.Rows.Count > 0)
                {
                    ChkQty = true;
                    return true;
                }
                    //if (Convert.ToString(DTMain.Rows[0]["SalesStructureNo"]) == Convert.ToString(DBData1.Rows[0]["StructureNo"]) && Convert.ToString((DTMain.Rows[0]["StateName"])) == Convert.ToString(DBData1.Rows[0]["StateName"]))
                    //{
                    //    ChkQty = true;
                    //    return true;
                    //}
                    //else
                    //{
                    //    MessageBox.Show("This Sales structure no is Mismatched  " + DTMain.Rows[0]["SalesStructureNo"].ToString() + ",Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //    ChkQty = false;
                    //    return false;
                    //}

                
                else
                {
                    MessageBox.Show("This Sales structure no is Mismatched  " +",Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    cancel();   
                    ChkQty = false;
                    return false;
                }
        
            }


        private void report()
        {
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataSet DS = new DataSet();
    
            dt = DtAllocate;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Level", typeof(string)));

            for (int i = 1; i < FlxGrdSalesStr.Rows.Count; i++)
            {
                DRow = DtData.NewRow();

                DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalesStr[i, 1]);
                DRow["Level"] = SW.SWGet_Name("RoleLevel", "SaleHireachy", "RoleName", Convert.ToString(FlxGrdSalesStr[i, 4]));
        
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            if (DtAllocate.Rows.Count != 0)
            {
                DS.Tables.Add(dt.Copy());
            }
            //DbLayer dblayerObj = new DbLayer();
            string strXml = DS.GetXml();

        }

        private void FlxGrdSalesStr_MouseClick(object sender, MouseEventArgs e)
        {
            

        }
       

        private void FlxGrdSalesStr_CellChanged(object sender, RowColEventArgs e)
        {
            if (FlxGrdSalesStr.ColSel == 5)
            {
                FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 6] = "";
                FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 8] = "";
                if (Convert.ToString(FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 1]) != "")
                {
                    int CurRow1 = FlxGrdSalesStr.RowSel;
                    FlxGrdSalesStr[CurRow1, 7] = SW.SWGet_Name("RoleLevel", "SaleHireachy", "RoleName", Convert.ToString(FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 5]));
                }
            }
        }

        private void FlxGrdSalesStr_AfterEdit(object sender, RowColEventArgs e)
        {
            
               
            
        }

        private void FlxGrdSalesStr_LeaveCell(object sender, EventArgs e)
        {
           
             
            
        }

        private void BtnSubmit_MouseHover(object sender, EventArgs e)
        {
          
            System.Windows.Forms.ToolTip ToolTip1 = new System.Windows.Forms.ToolTip();
            ToolTip1.SetToolTip(this.BtnSubmit, this.BtnSubmit.Text);
        
        }

        private void CmbState_MouseHover(object sender, EventArgs e)
        {
            System.Windows.Forms.ToolTip buttonToolTip = new System.Windows.Forms.ToolTip();
          
buttonToolTip.ToolTipTitle = "Button Tooltip";
buttonToolTip.UseFading = true;
buttonToolTip.UseAnimation = true;
buttonToolTip.IsBalloon = true;
 
buttonToolTip.ShowAlways = true;
 
buttonToolTip.AutoPopDelay = 5000;
buttonToolTip.InitialDelay = 1000;
buttonToolTip.ReshowDelay = 500;

buttonToolTip.SetToolTip(CmbState, "Click me to execute.");

        }

        public void showGrid(string EmpCode, string EmpName)
        {
            FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 8] = EmpCode;
            FlxGrdSalesStr[FlxGrdSalesStr.RowSel, 6] = EmpName;
        }

        private void GridData()
        {
            if (FlxGrdSalesStr.ColSel == 6)
            {
                int CurRow1 = FlxGrdSalesStr.RowSel;
                if (Convert.ToString(FlxGrdSalesStr[CurRow1, 7]) != "")
                {
                    DataTable Dt = new DataTable();
                    DataTable DtData = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow = null;
                    DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                    DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));

                    //ArrayList aa = new ArrayList();

                    //int level = Convert.ToInt16(FlxGrdSalesStr[CurRow1, 7]);
                    //for (int i = 1; i < FlxGrdSalesStr.Rows.Count; i++)
                    //{
                    //    if (Convert.ToInt16(FlxGrdSalesStr[i, 7]) < level)
                    //    {
                    //        aa.Add(Convert.ToInt16(FlxGrdSalesStr[i, 7]));
                    //    }
                    //}

                    //int max = Convert.ToInt16(aa.ToArray().Distinct().Max());
                    int max1 = 0;
                    if (Convert.ToInt16(FlxGrdSalesStr[CurRow1, 7]) != 1)
                    {
                       // dt = BL.Selectsalesstructure(FlxGrdSalesStr[CurRow1, 7].ToString(), 0, "ReportLevel", "", "", "", "", "");
                        //if (dt.Rows.Count > 0)
                        //{
                            max1 = Convert.ToInt16(FlxGrdSalesStr[CurRow1, 7]);
                       // }
                        //if (max == max1)
                        //{
                            for (int i = 1; i < FlxGrdSalesStr.Rows.Count; i++)
                            {

                                if (Convert.ToInt16(FlxGrdSalesStr[i, 7]) < max1)
                                {

                                    DRow = DtData.NewRow();
                                    DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalesStr[i, 1]);
                                    DRow["EmployeeName"] = Convert.ToString(FlxGrdSalesStr[i, 2]);
                                    DtData.Rows.Add(DRow);
                                    DtAllocate = DtData;

                                }
                            }
                            PopRow = FlxGrdSalesStr.RowSel;
                            PopUp pop = new PopUp();
                            pop.Data(DtAllocate, this, "Salesstructrue",null);
                            pop.ShowDialog();
                          
                        //}
                    }
                }
            }
        }

    }
}


