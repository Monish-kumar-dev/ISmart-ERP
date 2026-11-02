using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmMachineCost : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmMachineCost()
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
        private void FrmInstrument_Load(object sender, EventArgs e)
        {
            try
            {
             
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                SW.SWFormButtonStatus(this, "Save");
                //Codegen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

           
        private void FrmInstrument_KeyPress(object sender, KeyPressEventArgs e)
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


        public void Callsearch(string _strOpt)
        {
            try
            {
               switch (_strOpt)
                {
                   
                    case "ItemCode":
                        SW.SWComSearch("select a.ItemCode,a.ItemName From Tbl_ItemHD a where a.MainGroup='FG'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Unit No", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "ItemCode":
                        TxtProJectCode.Text = FrmView.listvar;
                        TxtProjectName.Text = FrmView.ListSubVar;
                        break;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

  
     
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com =TxtProJectCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Machine", typeof(String)));
            DtData.Columns.Add(new DataColumn("Make", typeof(String)));
            DtData.Columns.Add(new DataColumn("Model", typeof(String)));
            DtData.Columns.Add(new DataColumn("CostHr", typeof(Double)));
            DtData.Columns.Add(new DataColumn("CostMin", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < GrdMaterialCost.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["ItemCode"] = Convert.ToString(com);
                DRow["Machine"] = Convert.ToString(GrdMaterialCost[i, 1]);
                DRow["Make"] = Convert.ToString(GrdMaterialCost[i, 2]);
                DRow["Model"] = Convert.ToString(GrdMaterialCost[i, 3]);
                DRow["CostHr"] = Convert.ToDouble(GrdMaterialCost[i, 4]);
                DRow["CostMin"] = Convert.ToDouble(GrdMaterialCost[i, 5]);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.MachineCost(TxtProJectCode.Text, DtAllocate, 
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BUTTONSUBMIT.Text = "&Submit";
                SW.SWCntrlsClear(this);
                GrdMaterialCost.Rows.Count = 1;
                GrdMaterialCost.Rows.Count = 2;
                //GrdMaterialCost.Rows.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FrmInstrument_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BUTTONSUBMIT_Click(object sender, EventArgs e)
        {
            try
            {
                if (BUTTONSUBMIT.Text == "&Submit")
                {
                     
                   StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
            
        private void ChangeRecord(string StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void BUTTONCANCEL_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    BUTTONSUBMIT.Text = "&Submit";
                    StrAction = "Save";
                    TxtItemCode.Focus();
                    //GrdMaterialCost.Rows.Clear();
                    GrdMaterialCost.Rows.Count = 1;
                    GrdMaterialCost.Rows.Count = 2;
                }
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
                GrdIns.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemp("", "MachineCost");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdIns.Rows.Add();
                        GrdIns[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        GrdIns[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", dt.Rows[0]["ItemCode"].ToString());

                    }
                }
                SW.SWRowHeaderNocomp(GrdIns);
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
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }            
        }
    

        private void TbInstrument_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbInstrument.SelectedTab.Text == "Edit")
                {
                    if (GrdIns.Rows.Count > 1)
                    {
                        SW.SWCntrlsClear(this);
                        //GrdIns.Rows.Count = 1;
                        StrAction = "Save";
                        GrdMaterialCost.Rows.Count = 1;
                        GrdMaterialCost.Rows.Count = 2;
                 
                        FillGrid();
                        StrAction = "Cancel";
                        SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                        SW.SWFormButtonStatus(this, "Cancel");
                       
                    }
                    else
                    {
                        GrdMaterialCost.Rows.Count = 1;
                        GrdMaterialCost.Rows.Count = 2;
                        FillGrid();
                      

                    }
                }

                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //GrdIns.Rows.Count = 1;
                        StrAction = "Save";
                        BUTTONSUBMIT.Text = "&Submit";
                        // Codegen();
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

 
        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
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


        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtsItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsItemName_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
                    FrmV.Show(this);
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

        public void DisplayDt(String SupplierCode)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMachineCostR(TxtProJectCode.Text, "SelectDt");
            GrdMaterialCost.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMaterialCost.Rows.Add();
                    GrdMaterialCost[i + 1, 1] = dt.Rows[i]["Machine"].ToString();
                    GrdMaterialCost[i + 1, 2] = dt.Rows[i]["Make"].ToString();
                    GrdMaterialCost[i + 1, 3] = dt.Rows[i]["Model"].ToString();
                    GrdMaterialCost[i + 1, 4] = dt.Rows[i]["CostHr"].ToString();
                    GrdMaterialCost[i + 1, 5] = dt.Rows[i]["CostMin"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMaterialCost);
            }
        }
        private void GrdIns_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if ( GrdIns.MouseRow > 0)
                  {
                    int Selectedrow =  GrdIns.Row;
                    if (Selectedrow >= 1)
                    {
                        if (Convert.ToString(GrdIns[Selectedrow, 1]) != "")
                        {
                            if (GrdIns.ColSel == 3)
                            {
                                    StrAction = "Update";
                                    BUTTONSUBMIT.Text = "&Update";
                                    SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                                    SW.SWFormButtonStatus(this, StrAction);
                                  
                                    TxtProJectCode.Text = Convert.ToString(GrdIns[Selectedrow, 1]);
                                    TxtProjectName.Text = Convert.ToString(GrdIns[Selectedrow, 2]);
                                    //DisplayHeaderTable(TxtInsNo.Text, "Select");
                                    DisplayDt(Convert.ToString(GrdIns[Selectedrow, 1]));
                                    TbInstrument.SelectedTab = Add;
                                    SW.SWFormButtonStatus(this, "Update");
                                }
                               else if (GrdIns.ColSel == 16)
                                {
                                    StrAction = "Delete";
                                    SW.SetFunctionalrights("Tool Maintenance", "Machine Cost");
                                    SW.SWFormButtonStatus(this, StrAction);
                                   if (MdlAuto.StrDelete == "0")
                                    {
                                        MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                                        return;
                                    }

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                    
                                        DeleteDtData = BL.SelectItemMasterTemp(Convert.ToString(GrdIns[Selectedrow, 1]), "DeleteMachine");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                           
                                           FillGrid();
                                            //Codegen();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCost");
            FrmV.ShowDialog(this);
        }


        private void CostMinCal()
        {

            Double _Qty, TotalAmts = 0;
            for (int i = 0; i < GrdMaterialCost.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdMaterialCost[i + 1, 4]);
                TotalAmts = Convert.ToDouble(_Qty)/60;
                GrdMaterialCost[i + 1, 5] = Convert.ToDouble(TotalAmts);

            }


        }

        private void TxtProJectCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCost");
            FrmV.ShowDialog(this);
        }

        private void TxtProJectCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCost");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtProJectCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCost");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

   
        private void GrdMaterialCost_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdMaterialCost.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdMaterialCost, GrdMaterialCost.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdMaterialCost);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdMaterialCost);
            }
        }

        private void GrdMaterialCost_Leave(object sender, EventArgs e)
        {
            CostMinCal();
        }

        private void GrdMaterialCost_LeaveCell(object sender, EventArgs e)
        {
            CostMinCal();
        }




    }
}
