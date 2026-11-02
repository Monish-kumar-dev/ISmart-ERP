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
    public partial class FrmOperation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        DataTable DtAllocate2 = new DataTable();

        public FrmOperation()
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

        private void FrmOperation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Operations");
                }
                
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtOpCode.Focus();
                FillGrid();
                
                DtData2.Columns.Add(new DataColumn("OpCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Characters", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Specification", typeof(String)));
                DtData2.Columns.Add(new DataColumn("TMinSign", typeof(String)));
                DtData2.Columns.Add(new DataColumn("TolMinimum", typeof(String)));
                DtData2.Columns.Add(new DataColumn("TMaxSign", typeof(String)));
                DtData2.Columns.Add(new DataColumn("TolMaximum", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Classification", typeof(String)));
                DtData2.Columns.Add(new DataColumn("MethOfCheck", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.OperationMasterDS("Fill", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["OperationCode"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["OperationName"].ToString();
                }
            }
        }    

        private void FrmOperation_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
            DataTable DtInsert = new DataTable();
            if (TxtRate.Text == "")
            {
                TxtRate.Text = "0.00";
            }
            DtAllocate2 = DtData2;
            DtInsert = BL.OperationMaster(Convert.ToString(TxtOpCode.Text).Trim(), TxtOpName.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,Convert.ToInt16(Chksplprocess.Checked),TxtTarNo.Text,
               DtAllocate2, Convert.ToInt16(CheckQc.Checked), Convert.ToInt16(ChkRmCon.Checked),TxtRate.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                CheckQc.Checked = false;

                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Operations");
                }
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtOpCode.Focus();
                DtData2.Rows.Clear(); 
                FillGrid();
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
                    case "Operation":
                        SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Tariff":
                        SW.SWComSearch("select TariffCode,TariffName from Tbl_Tariff", "Tariff", "TariffCode", "TariffName", this, "", "HSN Code", "HSN Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Character":
                        SW.SWComSearch("select distinct Characters from Tbl_OperationPara", "Character", "Characters", "", this, "", "Characterstics", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MethodCheck":
                        SW.SWComSearch("select distinct MethOfCheck from Tbl_OperationPara", "MethodCheck", "MethOfCheck", "", this, "", "Method Of Check", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Operation":
                        TxtSOperationCode.Text = FrmView.listvar;
                        break;
                    case "Tariff":
                        TxtTarNo.Text = FrmView.listvar;
                        break;

                    case "Character":
                        int RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            flowgridinner.CurrentRow.Cells[1].Value = FrmView.listvar;
                            flowgridinner.CurrentRow.Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.CurrentRow.Cells[2];
                        }
                        break;

                    case "MethodCheck":
                        RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount].Cells[0];
                        }
                        else
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.CurrentRow.Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[0];
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOperation_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Operations");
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

        private void TxtOpCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOpCode.Text != "" && (StrAction == "Save"))
                {
                    if (SW.ChkRepeatData("Tbl_Operation", "OperationCode", TxtOpCode.Text) == false)
                    {
                        TxtOpCode.Text = "";
                        TxtOpCode.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtOpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    TxtOpCode.ReadOnly = true;
                }
                else
                {
                    TxtOpCode.ReadOnly = false;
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
                if (TxtOpCode.Text == "")
                {
                    MessageBox.Show("Operation Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOpCode.Focus();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Operations");
                }
              
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DtData2.Rows.Clear(); 
                    TxtOpCode.Focus();
                    CheckQc.Checked = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOperation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Operation Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Operation Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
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

        private void TxtSOperationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Operation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSOperationCode_Enter(object sender, EventArgs e)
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

        private void TxtSOperationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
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

        private void TxtSOperationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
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

        private void TxtSOperationCode_Leave(object sender, EventArgs e)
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

        private void TxtSOperationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSOperationCode.Text != "")
                {
                    GrdOperation.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.OperationMasterDS("Select", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["OperationCode"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["OperationName"].ToString();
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
                TxtSOperationCode.Clear();
                FillGrid();
                TxtSOperationCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }           
        }
        public void DisplayHeaderTable(String Type, String OperationCode)
        {
            DataSet DS = new DataSet();
            DS = BL.OperationMasterDS("Select", OperationCode);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)            
            {
                  TxtOpCode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                   TxtOpName.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
                   if (!string.IsNullOrEmpty(DS.Tables[0].Rows[0]["SpecialProcess"].ToString()))
                   {

                       Chksplprocess.Checked = Convert.ToBoolean(DS.Tables[0].Rows[0]["SpecialProcess"]);
                   }
                   CheckQc.Checked = Convert.ToBoolean(DS.Tables[0].Rows[0]["ChkQc"]);
                   if (!string.IsNullOrEmpty(DS.Tables[0].Rows[0]["RmConversion"].ToString()))
                   {
                       ChkRmCon.Checked = Convert.ToBoolean(DS.Tables[0].Rows[0]["RmConversion"]);
                   }
                   TxtTarNo.Text = Convert.ToString(DS.Tables[0].Rows[0]["SACCODE"]);
                   TxtRate.Text = Convert.ToString(DS.Tables[0].Rows[0]["Rate"]);
            }
        }
        public void DisplayHeaderInner(String Type, String OperationCode)
        {
            DataSet DS = new DataSet();
            DS = BL.OperationMasterDS("SelectPara", OperationCode);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DtData2 = DS.Tables[0].Copy();
            }
        }
        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "")
                {
                    //FrmOperation_Activated("", e);
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "Operations");
                    }
                   
                    if (GrdOperation.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        DisplayHeaderTable("Select", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayHeaderInner("SelectPara", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        SW.SWFormButtonStatus(this, "Update");
                        TxtOpName.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Production", "Operations");
                        //FrmOperation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }                                                                                              
                        if (SW.ChkReverseData("This Operation Code", "Tbl_FlowProcessDt", "OpCode", (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value)), "", "", "Flow Process") == false)
                        {
                            if (SW.ChkReverseData("This Operation Code", "Tbl_FlowProcessDt", "OperationCode", (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value)), "", "", "SubContractor Vs Operaton Mapping") == false)
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.OperationMaster(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "", "Delete",
                                        Convert.ToInt16(Chksplprocess.Checked), TxtTarNo.Text, DtData2,
                                        Convert.ToInt16(CheckQc.Checked), Convert.ToInt16(ChkRmCon.Checked), TxtRate.Text);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtOpCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_Operation", "OperationCode", TxtOpCode.Text) == false)
                        {
                            TxtOpCode.Text = "";
                            TxtOpCode.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtTarNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Tariff");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
            FrmV.ShowDialog(this);
        }

        private void TxtTarNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtTarNo, label27, 0);
        }

        private void TxtTarNo_Leave(object sender, EventArgs e)
        {
            label27.Visible = false;
        }

        private void TxtTarNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Tariff");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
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

        private void TxtTarNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Tariff");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Operation");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void BtnParameter_Click(object sender, EventArgs e)
        {
            InnerPanel.Visible = true;
            InnerPanel.BringToFront();
            flowgridinner.Visible = true;
                      
            TxtOperatinCode.Text = TxtOpCode.Text;
            TxtOperationName.Text = TxtOpName.Text;
            if (DtData2.Rows.Count >= 1)
            {
                FillInnerGridInsp(DtData2, "DtData2");
            }
        }
        private void FillInnerGridInsp(DataTable DataTab, String st)
        {
            try
            {
                
                if (!string.IsNullOrEmpty(Convert.ToString(TxtOpCode.Text)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData2")
                    {
                        flowgridinner.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["OpCode"].ToString() == TxtOperatinCode.Text ))
                            {
                                flowgridinner.Rows.Add();
                                flowgridinner.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                flowgridinner.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Characters"].ToString();
                                flowgridinner.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Specification"].ToString();
                                flowgridinner.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["TMinSign"].ToString();
                                flowgridinner.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["TolMinimum"].ToString();
                                flowgridinner.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TMaxSign"].ToString();
                                flowgridinner.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TolMaximum"].ToString();
                                flowgridinner.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Classification"].ToString();
                                flowgridinner.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MethOfCheck"].ToString();
                                intr += 1;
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(TxtOpCode.Text);
                        if ((DtData2.Rows[j - 1][0].ToString() == OpCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData2);
                for (int i = 0; i < flowgridinner.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["OpCode"] = TxtOpCode.Text;
                    DRow2["Type"] = Convert.ToString(flowgridinner.Rows[i].Cells[0].Value);
                    DRow2["Characters"] = Convert.ToString(flowgridinner.Rows[i].Cells[1].Value);
                    DRow2["Specification"] = Convert.ToString(flowgridinner.Rows[i].Cells[2].Value);
                    DRow2["TMinSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[3].Value);
                    DRow2["TolMinimum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[4].Value);
                    DRow2["TMaxSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[5].Value);
                    DRow2["TolMaximum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[6].Value);
                    DRow2["Classification"] = Convert.ToString(flowgridinner.Rows[i].Cells[7].Value);
                    DRow2["MethOfCheck"] = Convert.ToString(flowgridinner.Rows[i].Cells[8].Value);
                    DRow2["SINo"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(flowgridinner.CurrentRow.Index) + 1;
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                flowgridinner.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void btnok_Click(object sender, EventArgs e)
        {
                  DataTable_Read();
                flowgridinner.Visible = false;
                InnerPanel.Visible = false;
              
        }

        private void button1_Click(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            InnerPanel.SendToBack();
        }

        private void flowgridinner_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    FrmView FrmV = new FrmView(this, "Operation");
                    FrmV.Show(this);
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    FrmView FrmV = new FrmView(this, "Operation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF2(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtOpCode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntGrnNo))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
        private void flowgridinner_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(flowgridinner, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (flowgridinner.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character");
                        FrmView FrmV = new FrmView(this, "Operation");
                        FrmV.Show(this);
                    }
                    else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        FrmView FrmV = new FrmView(this, "Operation");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    flowgridinner.Rows.Insert(flowgridinner.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(flowgridinner);
                    InnerDataDelF2(DtData2, Convert.ToString(TxtOpCode.Text), "");
                }
                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgridinner_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void flowgridinner_Enter(object sender, EventArgs e)
        {
            
        }

        private void flowgridinner_Leave(object sender, EventArgs e)
        {
           
        }

        private void CheckQc_CheckedChanged(object sender, EventArgs e)
        {
            if (CheckQc.Checked == true)
            {
                BtnParameter.Enabled = true;
            }
            else
            {
                BtnParameter.Enabled = false;
            }
        }

        private void flowgridinner_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    lblhelp3.Visible = true;
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    lblhelp3.Visible = true;
                }
                if (flowgridinner.RowCount > 1)
                {
                    LblRowDel1.Visible = true;
                }
                else
                {
                    LblRowDel1.Visible = false;
                }
                LblRowIns1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.RowCount > 1)
                {
                    LblRowDel1.Visible = true;
                }
                else
                {
                    LblRowDel1.Visible = false;
                }
                LblRowIns1.Visible = false;
                lblhelp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtRate_KeyPress(object sender, KeyPressEventArgs e)
        {
           // e.Handled = !char.IsDigit(e.KeyChar) && !char.IsControl(e.KeyChar);

            SW.SWNumeric(TxtRate.Text, e);
        }
    }
}
