using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmMachine : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        

        public FrmMachine()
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

        private void FrmMachine_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridMachine);
                SW.SWRowHeaderNo(GridMachine);
                SW.SWGridColor(GrdSMachine);
                SW.SWRowHeaderNo(GrdSMachine);
                SW.SWGridColor(GridOP);
                SW.SWRowHeaderNo(GridOP);

                SW.SWGridColor(GrdCapacity);
                SW.SWRowHeaderNo(GrdCapacity);
                SW.SWFormColor(this);
                SW.SetFunctionalrights("Production", "Machine Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                txtcatcode.Focus();
                DTP1.Value = DateTime.Now;

            

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Machine":
                        SW.SWComSearch("SELECT MachineCode,MachineName FROM Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine No", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Category":
                        SW.SWComSearch("select CategoryCode,CategoryName from Tbl_MacCategory", "Category", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select a.ItemCode,b.ItemName,b.UOM from Tbl_FlowProcessHd a,Tbl_ItemHd b", "Part", "a.ItemCode", "b.ItemName", this, "", "Product Code", "Product Name", "Desc", "b.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                        SW.SWComSearch("select distinct b.OperationCode,b.OPerationName from tbl_operation B ", "Operation", "b.OperationCode", "b.OPerationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":

                        SW.SWComSearch("SELECT distinct A.LocationCode ,A.LocationName  FROM Tbl_Location A where 1=1 ", "Location", "A.LocationCode", "A.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    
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
                    case "Machine":
                        TxtSMachineCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocation.Text = FrmView.listvar;
                        break;

                    case "Category":
                        txtcatcode.Text = FrmView.listvar;
                        txtCatName.Text = FrmView.ListSubVar;
                        txtMacCode.Focus();
                        break;

                    case "Part":
                         int RowCount = GridMachine.RowCount;
                         if ((GridMachine.CurrentCell.RowIndex + 1) == RowCount)
                         {
                             if (SW.SWGridCheckReapted(GridMachine, FrmView.listvar, 0))
                             {
                                 int row = 0;
                                 GridMachine.Rows.Add();
                                 row = GridMachine.RowCount;
                                 GridMachine.Rows[row - 2].Cells[0].Value = FrmView.listvar;
                                 GridMachine.Rows[row - 2].Cells[1].Value = FrmView.ListSubVar;
                                 GridMachine.Rows[row - 2].Cells[2].Value = FrmView.ListSubVar1;
                                 GridMachine.Rows[row - 2].Cells[3].Selected = true;
                                 GridMachine.CurrentCell = GridMachine.Rows[row - 2].Cells[3];

                             }
                             else
                             {
                                 MessageBox.Show("This Part No Already Exist");
                             }
                         }
                         else
                         {
                             if (SW.SWGridCheckReapted(GridMachine, FrmView.listvar, 0))
                             {
                                 int row = 0;
                                 GridMachine.Rows.Add();
                                 row = GridMachine.RowCount;
                                 GridMachine.CurrentRow.Cells[0].Value = FrmView.listvar;
                                 GridMachine.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                 GridMachine.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                 GridMachine.CurrentRow.Cells[3].Selected = true;
                                 GridMachine.CurrentCell = GridMachine.CurrentRow.Cells[3];

                             }
                             else
                             {
                                 MessageBox.Show("This Part No Already Exist");
                             }
                         }
                         
                        break;

                    case "Operation":
                        RowCount = GridOP.RowCount;
                         if ((GridOP.CurrentCell.RowIndex + 1) == RowCount)
                         {
                             if (SW.SWGridCheckReapted(GridOP, FrmView.listvar, 0))
                             {
                                 GridOP.Rows.Add();
                                 RowCount = GridOP.RowCount;
                                 GridOP.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                                 GridOP.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                                 GridOP.Rows[RowCount - 2].Cells[1].Selected = true;
                                 GridOP.CurrentCell = GridOP.Rows[RowCount - 2].Cells[1];
                             }
                             else
                             {
                                 MessageBox.Show("This Operation Already Exist");
                             }
                         }
                         else
                         {
                             if (SW.SWGridCheckReapted(GridOP, FrmView.listvar, 0))
                             {
                                 GridOP.Rows.Add();
                                 RowCount = GridOP.RowCount;
                                 GridOP.CurrentRow.Cells[0].Value = FrmView.listvar;
                                 GridOP.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                 GridOP.CurrentRow.Cells[1].Selected = true;
                                 GridOP.CurrentCell = GridOP.Rows[RowCount - 2].Cells[1];
                             }
                             else
                             {
                                 MessageBox.Show("This Operation Already Exist");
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

        public void DisplayInner(string FlagType, string MachineCode)
        {
            try
            {
                //DtData1 = new DataTable();
                //DtData1 = BL.Machineselect(FlagType, MachineCode);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string MachinCode)
        {
            try
            {               
                DataTable dt = new DataTable();              
                dt = BL.Machineselect("SelectDt", MachinCode);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GridOP.Rows.Add();
                        GridOP.Rows[i].Cells[0].Value = dt.Rows[i]["Operation"].ToString();
                        GridOP.Rows[i].Cells[1].Value = SW.SWGet_Name("operationname", "tbl_operation", "OperationCode", dt.Rows[i]["Operation"].ToString());
                       
                    }
                }                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtCapacity(string MachinCode)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.Machineselect("SelectCapacity", MachinCode);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {

                        GrdCapacity.Rows.Add();
                        GrdCapacity.Rows[i].Cells[0].Value = dt.Rows[i]["Capacity"].ToString();
                        GrdCapacity.Rows[i].Cells[1].Value = dt.Rows[i]["minimum"].ToString();
                        GrdCapacity.Rows[i].Cells[2].Value = dt.Rows[i]["Maximum"].ToString();                     

                    }
                    SW.SWRowHeaderNo(GrdCapacity);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string MachinCode)
        {
            try
            {                
                DataTable dt = new DataTable();             
                dt = BL.Machineselect("SelectHd", MachinCode);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        txtcatcode.Text = dt.Rows[i]["CategoryCode"].ToString();
                        txtCatName.Text = dt.Rows[i]["CategoryName"].ToString();
                        txtMacCode.Text = dt.Rows[i]["MachineCode"].ToString();
                        txtMacName.Text = dt.Rows[i]["MachineName"].ToString();
                        txtCapcity.Text = dt.Rows[i]["Capacity"].ToString();
                        txtMake.Text = dt.Rows[i]["Make"].ToString();
                        txtModel.Text = dt.Rows[i]["Model"].ToString();
                        TxtLocation.Text = dt.Rows[i]["Location"].ToString();
                        if (Convert.ToString(dt.Rows[i]["ManufacturedDate"]) == "")
                        {
                            DTP1.Text = "";
                        }
                        else
                        {
                            DTP1.Text = (Convert.ToDateTime(dt.Rows[i]["ManufacturedDate"]).ToString("dd/MM/yyyy"));
                        }
                        string Production;
                        Production = Convert.ToString(dt.Rows[i]["Productive"].ToString());
                        if (RdoProd.Checked == true)
                        {
                            Production = "Productive";
                        }
                        else if (RdoNProd.Checked == true)
                        {
                            Production = "NonProductive";
                        }
                        String sChkActive;
                        sChkActive = Convert.ToString(dt.Rows[i]["Inactive"].ToString());
                        if (Convert.ToString(sChkActive) == Convert.ToString("1"))
                        {
                            ChkActive.Checked = true;
                        }
                        else
                        {
                            ChkActive.Checked = false;
                        }

                        if (Convert.ToString(dt.Rows[i]["TotalAvalabilityHours"]) == "")
                        {
                            TxtStartTime.Text = "";
                        }
                        else
                        {
                            TxtStartTime.Text = dt.Rows[i]["TotalAvalabilityHours"].ToString();
                        }

                        if (!string.IsNullOrEmpty(dt.Rows[i]["MachineApplicable"].ToString()))
                        {
                            Chkmachine.Checked = Convert.ToInt32(dt.Rows[i]["MachineApplicable"]) == 1 ? true : false;
                        }
                       
                        TxtMachCost.Text = Convert.ToString(dt.Rows[i]["MachineCost"].ToString());
                        if (Convert.ToString(dt.Rows[i]["PlannedCleanTime"]) == "")
                        {
                            TxtPlannedClean.Text = "";
                        }
                        else
                        {
                            TxtPlannedClean.Text = dt.Rows[i]["PlannedCleanTime"].ToString();
                        }
                        if (Convert.ToString(dt.Rows[i]["DailyMaintence"]) == "")
                        {
                            TxtDailyMaintence.Text = "";
                        }
                        else
                        {
                            TxtDailyMaintence.Text = dt.Rows[i]["DailyMaintence"].ToString();
                        }
                    }
                }               
            }
            catch (Exception ex)
            {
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = txtMacCode.Text;
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GridOP.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["MachineCode"] = Convert.ToString(com);
                DRow["OperationCode"] = Convert.ToString(GridOP.Rows[i].Cells[0].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1;

            DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Capacity", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Minimum", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Maximum", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdCapacity.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["MachineCode"] = Convert.ToString(com);
                //DRow1["OperationCode"] = Convert.ToString(GrdCapacity.Rows[i].Cells[0].Value);
                DRow1["Capacity"] = Convert.ToString(GrdCapacity.Rows[i].Cells[0].Value);
                DRow1["Minimum"] = Convert.ToString(GrdCapacity.Rows[i].Cells[1].Value);
                DRow1["Maximum"] = Convert.ToString(GrdCapacity.Rows[i].Cells[2].Value);
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

            }




            String sChkActive;
            if (ChkActive.Checked == true)
            {
                sChkActive = "1";
            }
            else
            {
                sChkActive = "0";
            }
            String Production = "";
            if (RdoProd.Checked == true)
            {
                Production = "Productive";
            }
            else if (RdoNProd.Checked == true)
            {
                Production = "NonProductive";
            }
            string DcCheck = Chkmachine.Checked == true ? "1" : "0";
            DtInsert = BL.Machine(txtcatcode.Text, txtCatName.Text, txtMacCode.Text, txtMacName.Text, txtCapcity.Text, txtMake.Text, txtModel.Text, DTP1.Text, 
            Production.ToString(), sChkActive, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
            DtAllocate1, DcCheck, TxtStartTime.Text, TxtMachCost.Text, TxtPlannedClean.Text, TxtDailyMaintence.Text, TxtLocation.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                GridOP.Rows.Clear();               
                GridMachine.Rows.Clear();
                GrdCapacity.Rows.Clear();       
               
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Machine Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();                
                txtcatcode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSMachine.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.MachineselectDS("", "Fill", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSMachine.Rows.Add();
                    GrdSMachine.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                    GrdSMachine.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                }
            }
        }

        private void txtcatcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" && e.KeyCode != Keys.Escape))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtcatcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridMachine_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {

                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridMachine, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridMachine.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridMachine);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridMachine.Rows.Insert(GridMachine.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridMachine);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void GridMachine_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GridMachine.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GridOP_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridOP, 0, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (GridOP.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String OperationCode;
                   OperationCode = Convert.ToString(GridOP.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GridOP);
                   
                }
                SW.SWRowHeaderNo(GridOP);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridOP_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridOP.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void btncancel_Click(object sender, EventArgs e)
        {
            
        }
       

        private void txtDt_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(txtDt.Text);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    txtDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        private void GridMachine_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
           
        }
       

        private void txtCapcity_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(txtCapcity.Text, e);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

        private void txtcatcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.VisibleF1Hlp(lbls1, lblhelp, 0);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void txtcatcode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void txtcatcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridMachine_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
           
        }
        private void GridMachine_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
           
        }
        private void txtCatName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void txtDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtDt);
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void FrmMachine_KeyPress(object sender, KeyPressEventArgs e)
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
        private void txtMacCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtMacCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_MachineHd", "MachineCode", txtMacCode.Text) == false)
                        {
                            txtMacCode.Text = "";
                            txtMacCode.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void GridMachine_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridMachine);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void GridOP_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridOP);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmMachine_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Machine Details");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridOP_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridOP.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                LblRowInsert.Visible = true;
                if (GridOP.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridOP_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                lblhelp1.Visible = false;
                LblRowInsert.Visible = false;
                lblrow.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridOP_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GridOP.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridOP_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridOP);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridMachine_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GridMachine.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                if (txtMacCode.Text == "")
                {
                    MessageBox.Show("Machine Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtMacCode.Focus();
                }
                if (txtMacName.Text == "")
                {
                    MessageBox.Show("Machine Name should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtMacName.Focus();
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

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Machine Details");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                  
             
                    GridOP.Rows.Clear();
                    GridMachine.Rows.Clear();
                    GrdCapacity.Rows.Clear();       
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    txtcatcode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpMachine_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {               
                TxtSMachineCode.Clear();               
                FillGrid();
                TxtSMachineCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMachineCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                        FrmV.Show(this);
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

        private void TxtSMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMachineCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMachineCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMachineCode.Text != "")
                {
                    GrdSMachine.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.MachineselectDS(FrmView.listvar, "SelectHD", "", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSMachine.Rows.Add();
                            GrdSMachine.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                            GrdSMachine.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSMachine_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSMachine.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Production", "Machine Details");
                        //FrmMachine_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        txtMacCode.Text = Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value);
                        txtMacName.Text = Convert.ToString(GrdSMachine.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable(Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value));
                        DisplayDtCapacity(Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value));
                        TbCtrlMachine.SelectedTab = TbAdd;
                        txtMacName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSMachine.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Production", "Machine Details");
                        //FrmMachine_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Machine No", "Tbl_PrdEntMac", "MachineCode", (Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value)), "", "", "Production Entry") == true)
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.Machineselect("Delete", Convert.ToString(GrdSMachine.CurrentRow.Cells[0].Value));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSMachineCode.Clear();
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

        private void GrdSMachine_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSMachine);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSMachine_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSMachine);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMachine_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Machine Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
               // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Machine Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void txtMacCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    txtMacCode.ReadOnly = true;
                }
                else
                {
                    txtMacCode.ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TbCtrlMachine_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlMachine.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Production", "Machine Details");
                    //DtData1.Rows.Clear();
                    GridOP.Rows.Clear();
                    GridMachine.Rows.Clear();
                    GrdCapacity.Rows.Clear();       
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");  
                    //Codegen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        GridOP.Rows.Clear();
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

        private void GrdCapacity_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCapacity);
        }

        private void GrdCapacity_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCapacity);
        }

        private void TxtStartTime_Enter(object sender, EventArgs e)
        {
            if (TxtStartTime.Text == "HH:MM:SS")
            {
                TxtStartTime.Text = "";
                TxtStartTime.ForeColor = Color.Gray;
            }
        }

        private void TxtStartTime_Leave(object sender, EventArgs e)
        {
            if (TxtStartTime.Text.Length == 0)
            {
                TxtStartTime.Text = "HH:MM:SS";
                TxtStartTime.ForeColor = Color.Gray;
            }
        }

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtStartTime);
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

        private void TxtPlannedClean_Enter(object sender, EventArgs e)
        {
            if (TxtPlannedClean.Text == "HH:MM:SS")
            {
                TxtPlannedClean.Text = "";
                TxtPlannedClean.ForeColor = Color.Gray;
            }
        }

        private void TxtPlannedClean_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTimeNew(keyascii, TxtPlannedClean);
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

        private void TxtPlannedClean_Leave(object sender, EventArgs e)
        {
            if (TxtPlannedClean.Text.Length == 0)
            {
                TxtPlannedClean.Text = "HH:MM:SS";
                TxtPlannedClean.ForeColor = Color.Gray;
            }
        }

        private void TxtDailyMaintence_Enter(object sender, EventArgs e)
        {
            if (TxtDailyMaintence.Text == "HH:MM:SS")
            {
                TxtDailyMaintence.Text = "";
                TxtDailyMaintence.ForeColor = Color.Gray;
            }
        }

        private void TxtDailyMaintence_Leave(object sender, EventArgs e)
        {
            if (TxtDailyMaintence.Text.Length == 0)
            {
                TxtDailyMaintence.Text = "HH:MM:SS";
                TxtDailyMaintence.ForeColor = Color.Gray;
            }
        }

        private void TxtDailyMaintence_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTimeNew(keyascii, TxtPlannedClean);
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

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                //if (StrAction == "Save")
                //{
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ( e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Machine");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
    }
}

    
