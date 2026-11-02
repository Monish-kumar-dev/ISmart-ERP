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

namespace SWOT_MFG
{
    public partial class FrmPayrollJvMapping : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";
        private string CustomerCode = "";
        public FrmPayrollJvMapping()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            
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

        protected void CodeGen()
        {
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {            
                case "Element":
                    SW.SWComSearch("Select a.ElementCode,b.Description from ruleenginehd a, Tbl_PayElementMaster b Where a.ElementCode=b.ElementCode", "Element", "a.ElementCode", "b.Description", this, "where", "Element Code", "Element Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("Select AccCode,AccName from Tbl_Account where Accyear='" + MdlAuto.StrAccYear + "'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Element":
                    int RowCount1 = FlxGrdCustItemMap.Rows.Count;
                    if ((FlxGrdCustItemMap.Row + 1) == RowCount1)
                        {

                            //if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmView.listvar, 1))
                            //{
                                RowCount1 = FlxGrdCustItemMap.Rows.Count;
                                FlxGrdCustItemMap[RowCount1 - 1, 1] = FrmView.listvar;
                                FlxGrdCustItemMap[RowCount1 - 1, 2] = FrmView.ListSubVar;
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This MachineCode Already Exist", SW.strCompanyName);
                            //}
                            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                        }
                        else
                        {
                            int selectRow1 = FlxGrdCustItemMap.Row;
                            //if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmView.listvar, 1))
                            //{
                                FlxGrdCustItemMap[selectRow1, 1] = FrmView.listvar;
                                FlxGrdCustItemMap[selectRow1, 2] = FrmView.ListSubVar;
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This MachineCode Already Exist", SW.strCompanyName);
                            //}
                            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                        }
                    break;
                case "Account":
                    int RowCount = FlxGrdCustItemMap.Rows.Count;
                    if ((FlxGrdCustItemMap.Row + 1) == RowCount)
                    {                        
                            RowCount = FlxGrdCustItemMap.Rows.Count;
                            FlxGrdCustItemMap[RowCount - 1, 3] = FrmView.listvar;
                            FlxGrdCustItemMap[RowCount - 1, 4] = FrmView.ListSubVar;
                     
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                        int selectRow1 = FlxGrdCustItemMap.Row;
                       
                            FlxGrdCustItemMap[selectRow1, 3] = FrmView.listvar;
                            FlxGrdCustItemMap[selectRow1, 4] = FrmView.ListSubVar;
                        
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    break;
            }
        }

        private void FillGrid()
        {
            DataTable dt1 = BL.SelectPayrolMapping("", "Selectdt");
            if (Convert.ToDouble(dt1.Rows[0]["Count"]) > 0)
            {
                FlxGrdCustItemMap.Rows.Count = 1;
                dt = BL.SelectPayrolMapping("", "Fill");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxGrdCustItemMap.Rows.Add();
                        FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["ElementCode"].ToString();
                        FlxGrdCustItemMap[i + 1, 2] = dt.Rows[i]["ElementName"].ToString();
                        FlxGrdCustItemMap[i + 1, 3] = dt.Rows[i]["LedgerCode"].ToString();
                        FlxGrdCustItemMap[i + 1, 4] = dt.Rows[i]["LedgerName"].ToString();
                        FlxGrdCustItemMap[i + 1, 5] = dt.Rows[i]["CrDr"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }

            }
            else
            {
                FlxGrdCustItemMap.Rows.Count = 2;
            }
        }
        private void FillData(DataTable dt)
        {
            //SFlxGrdMacChkMap.Rows.Count = 1;
            //if (dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt.Rows.Count; i++)
            //    {
            //        SFlxGrdMacChkMap.Rows.Add();
            //        SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
            //        SFlxGrdMacChkMap[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
            //        SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["TermsType"].ToString();
            //    }
            //}
        }

        private void CalculateTotalPages(int PageSize)
        {
            //dt = BL.SelectCustItemMap("", "Show", "", "");
            //int rowCount = dt.Rows.Count;
            //this.TotalPage = rowCount / PageSize;
            //if (rowCount % PageSize > 0) // if remainder is more than  zero 
            //{
            //    this.TotalPage += 1;
            //}

        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            //if (SFlxGrdMacChkMap.Rows.Count > 1)
            //{
            //    if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            //    {
            //        if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
            //        {
            //            CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
            //            FillGrid();
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Page Number Should Not be Empty");
            //        TxtPageNo.Text = "1";
            //    }
            //}
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            //if (SFlxGrdMacChkMap.Rows.Count > 1)
            //{
            //    if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            //    {
            //        SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

            //        if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
            //        {
            //            MessageBox.Show(" Maximum pages are " + TotalPage + "");
            //            if (this.TotalPage > 0)
            //            {
            //                this.CurrentPageIndex = 1;
            //                TxtPageNo.Text = CurrentPageIndex.ToString();
            //            }
            //        }

            //    }
            //    else
            //    {
            //        TxtPageNo.Clear();
            //        TxtPageNo.Focus();
            //    }
            //}

        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            //if (SFlxGrdMacChkMap.Rows.Count > 1)
            //{
            //    if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            //    {
            //        SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            //    }
            //}
        }

        private void txtPageSize_Validated(object sender, EventArgs e)
        {
            
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
         //   SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            //if (this.CurrentPageIndex > 1)
            //{
            //    this.CurrentPageIndex--;
            //    TxtPageNo.Text = CurrentPageIndex.ToString();
            //    FillGrid();
            //}
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            //this.CurrentPageIndex = TotalPage;
            //TxtPageNo.Text = CurrentPageIndex.ToString();
            //FillGrid();
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            //if (this.CurrentPageIndex < this.TotalPage)
            //{
            //    this.CurrentPageIndex++;
            //    TxtPageNo.Text = CurrentPageIndex.ToString();
            //    FillGrid();

            //}
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            //if (this.CurrentPageIndex > 1)
            //{
            //    this.CurrentPageIndex--;
            //    TxtPageNo.Text = CurrentPageIndex.ToString();
            //    FillGrid();
            //}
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
                if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
                {
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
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
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCustItemMap(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCustItemMap(StrFlagtype);
            }
        }

        private void InsertCustItemMap(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ElementName", typeof(String)));
            DtData.Columns.Add(new DataColumn("LedgerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("LedgerName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CrDr", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
            for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
            {
                
                DRow = DtData.NewRow();
                DRow["ElementCode"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 1]);
                DRow["ElementName"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 2]);
                DRow["LedgerCode"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 3]);
                DRow["LedgerName"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 4]);
                DRow["CrDr"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 5]);
                DRow["SlNo"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String sChkDefault;
           
            dt.Rows.Clear();

            dt = BL.InsertPayrolMapping(SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "PayrollJV Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
               
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Accounts", "PayrollJV Mapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
              
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            //TxtSEntryNo.Clear();
            //FillGrid();
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            //CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            //this.CurrentPageIndex = 1;
            //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            //if (this.TotalPage > 0)
            //{
            //    TxtPageNo.Text = "1";
            //}
            //FillGrid();
            //TxtPageNo_Validated("", e);
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            //if (TxtSEntryNo.Text.Length == 0)
            //{
            //    TxtSEntryNo.Text = "Press F1 For Choose";
            //    TxtSEntryNo.ForeColor = Color.LightGray;
            //}   
        }
        private void WaterMark()
        {
            //TxtSMacCode.ForeColor = Color.LightGray;
            //TxtSMacCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String CustCode,String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectFeasibilityReg(CustCode, Type, "", "");
            if (dt.Rows.Count > 0)
            {
                
            }
        }

        public void DisplayDt( String CustCode,String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectFeasibilityReg(CustCode, Type, "", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "Description"] = DT.Rows[i]["Description"].ToString();
                    if (Convert.ToString(DT.Rows[i]["Criteria"]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 2] = true;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 2] = false;
                    }
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
           
        }
   
        private void BtnGet_Click(object sender, EventArgs e)
        { 
            
        }

        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
           
        }

        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            
        }

        private void CmbMainType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMainType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {
            LblRowInsert.Visible = true;
            lblrow.Visible = true;    
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            
        }

        private void FrmTermsCondition_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Accounts", "PayrollJV Mapping");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmTermsCondition_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Accounts", "PayrollJV Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");

            SW.SWFormColor(this);

            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectPayrolMapping("", "Selectdt");
            if (Convert.ToDouble(dt1.Rows[0]["Count"]) > 0)
            {
                FlxGrdCustItemMap.Rows.Count = 1;
                dt = BL.SelectPayrolMapping("", "Fill");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxGrdCustItemMap.Rows.Add();
                        FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["ElementCode"].ToString();
                        FlxGrdCustItemMap[i + 1, 2] = dt.Rows[i]["ElementName"].ToString();
                        FlxGrdCustItemMap[i + 1, 3] = dt.Rows[i]["LedgerCode"].ToString();
                        FlxGrdCustItemMap[i + 1, 4] = dt.Rows[i]["LedgerName"].ToString();
                        FlxGrdCustItemMap[i + 1, 5] = dt.Rows[i]["CrDr"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }

            }
            else
            {
                FlxGrdCustItemMap.Rows.Count = 2;
            }
        }
        private void FrmTermsCondition_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Terms");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Feasibility");
            FrmV.ShowDialog(this);
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Feasibility");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdCustItemMap.ColSel == 1)
                {
                    Callsearch("Element");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                    FrmV.ShowDialog(this);
                }
                if (FlxGrdCustItemMap.ColSel == 3)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                    FrmV.ShowDialog(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
        }

        private void TxtTermsType_Leave(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tmpvar()
        {
           
        }

        private void TxtTermsType_Validated(object sender, EventArgs e)
        {
            
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void FlxGrdCustItemMap_TextChanged(object sender, EventArgs e)
        {

            //DataTable dt = new DataTable();
            //int selectedRow = FlxGrdCustItemMap.Row;
            //if (selectedRow > 1)
            //{
            //    String Description = Convert.ToString(FlxGrdCustItemMap[selectedRow, 1]);

            //    dt = BL.SelectFeasibilityReg(Description, "MovedDescription", "", "");
            //    if (dt.Rows.Count > 0)
            //    {
            //        if (Convert.ToDouble(dt.Rows[0]["Description"]) >= 1)
            //        {
            //            MessageBox.Show("This Description Already Moved ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //            BtnSubmit.Enabled = false;
            //            return;
            //        }

            //    }
            //}
        }

        private void FlxGrdCustItemMap_BeforeEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            //DataTable dt = new DataTable();
            //int selectedRow = FlxGrdCustItemMap.Row;
            //if (selectedRow > 1)
            //{

            //    String Description = Convert.ToString(FlxGrdCustItemMap[selectedRow, 1]);

            //    dt = BL.SelectFeasibilityReg(Description, "MovedDescription", "", "");
            //    if (dt.Rows.Count > 0)
            //    {
            //        if (Convert.ToDouble(dt.Rows[0]["Description"]) >= 1)
            //        {
            //            MessageBox.Show("This Description Already Moved ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //            BtnSubmit.Enabled = false;
            //            return;
            //        }

            //    }
            //}
        }

        private void FlxGrdCustItemMap_EnterCell(object sender, EventArgs e)
        {

            //DataTable dt = new DataTable();
            //int selectedRow = FlxGrdCustItemMap.Row;
            //if (selectedRow > 1)
            //{
            //    String Description = Convert.ToString(FlxGrdCustItemMap[selectedRow, 1]);


            //    dt = BL.SelectFeasibilityReg(Description, "MovedDescription", "", "");
            //    if (dt.Rows.Count > 0)
            //    {
            //        if (Convert.ToDouble(dt.Rows[0]["Description"]) >= 1)
            //        {
            //            MessageBox.Show("This Description Already Moved ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //            BtnSubmit.Enabled = false;
            //            return;
            //        }

            //    }
            //}
        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                Callsearch("Element");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                FrmV.Show(this);
            }
            if (FlxGrdCustItemMap.ColSel == 3)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                FrmV.Show(this);
            }
        }

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                Callsearch("Element");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                FrmV.ShowDialog(this);
            }
            if (FlxGrdCustItemMap.ColSel == 3)
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayJVmapping");
                FrmV.ShowDialog(this);
            }
        }
    }
}
