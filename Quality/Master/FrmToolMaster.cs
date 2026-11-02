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

namespace SWOT_MFG
{
    public partial class FrmToolMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult;
      
        public FrmToolMaster()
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


        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_Enter(object sender, EventArgs e)
        {
            try
            {
               // LblF1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblF1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void FrmInstrument_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Tool Master");
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Txtstroke.Visible = true;
                lblreason.Visible = true;
                FillGrid();
                Txtcuttingland.Focus();
                //Codegen();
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
            GrdGauge.Rows.Count = 1;
            DataTable Dt = new DataTable();
            Dt = BL.ToolMasterSelect1("FillGrid", "", "");
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdGauge.Rows.Add();
                    GrdGauge[i + 1, 1] = Dt.Rows[i]["ToolNo"].ToString();
                    GrdGauge[i + 1, 2] = Dt.Rows[i]["ToolName"].ToString();
                   // GrdGauge[i + 1, 3] = Dt.Rows[i]["Machinecode"].ToString();
                    GrdGauge[i + 1, 4] = Dt.Rows[i]["Itemcode"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdGauge);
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
                    case "Machine":
                        SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
                    case "ToolNo":
                       //SW.SWComSearch("select ToolNo,ToolName,Itemcode from Tbl_ToolMasterhd where 1=1", "ToolNo", "ToolNo", "ToolName", this, "where", "Tool No", "Tool Name", "Asc", "Itemcode", "Item code", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch(" select distinct ToolNo,ToolName,a.Itemcode,CustomerPartNo from Tbl_ToolMasterhd a inner join tbl_itemhd b on a.itemcode=b.itemcode where 1=1", "ToolNo", "ToolNo", "ToolName", this, "where", "Tool No", "Tool Name", "Asc", "a.Itemcode", "Item code", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                       break;
                    case "ItemCode":
                       //SW.SWComSearch("select distinct a.ItemCode,a.ItemName from Tbl_ItemHd a left join Tbl_ToolMasterhd b on a.ItemCode=b.Itemcode where 1=1 and a.ItemCode not in (select c.itemcode from Tbl_ToolMasterhd c) and a.MainGroup='TO' and a.SubGroup = '" + Txtsupgroup.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ItemHd a left join Tbl_ToolMasterhd b on a.ItemCode=b.Itemcode where 1=1 and a.ItemCode not in (select c.itemcode from Tbl_ToolMasterhd c) and a.Category='Machine Tools' and a.SubGroup = '" + Txtsupgroup.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
                    case "Subgroupcode":
                       //SW.SWComSearch("select distinct  a.SubGroup,b.SubGroupName from Tbl_ItemHd a, Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode", "Subgroupcode", "a.SubGroup", "b.SubGroupName", this, "where", "Sub group code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("select distinct  a.SubGroup,b.SubGroupName from Tbl_ItemHd a, Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode  and a.Category='Machine Tools' ", "Subgroupcode", "a.SubGroup", "b.SubGroupName", this, "where", "Sub group code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "ToolNo":
                        TxtSInstCode.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text=FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtToolNo.Text = FrmView.listvar;
                        TxtToolName.Text = FrmView.ListSubVar;
                        break;

                    case "Subgroupcode":
                        Txtsupgroup.Text = FrmView.listvar;
                        TxtsubGroupName.Text = FrmView.ListSubVar;
                        break;
                    case "Machine":
                      int RowCount = GrdFixture.RowCount;
                        if ((GrdFixture.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                RowCount = GrdFixture.RowCount;
                                GrdFixture.Rows.Add();
                                GrdFixture.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdFixture.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdFixture.Rows[RowCount].Cells[0].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.Rows[RowCount].Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("This Part Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                GrdFixture.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdFixture.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdFixture.CurrentRow.Cells[0].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.CurrentRow.Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("This Part Code Already Exist", SW.strCompanyName);
                            }
                        }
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
        public void DisplayDtTable(String FixCode)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.ToolMasterSelect1("SelectDt", TxtToolNo.Text, "");
                if (dt.Rows.Count > 0)
                {
                    GrdFixture.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdFixture.Rows.Add();
                       // GrdFixture.Rows[i].Cells[0].Value = dt.Rows[i]["ToolNo"].ToString();
                        GrdFixture.Rows[i].Cells[0].Value = dt.Rows[i]["Machinecode"].ToString();
                        GrdFixture.Rows[i].Cells[1].Value = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "Machinecode", dt.Rows[i]["Machinecode"].ToString());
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

        private void DisplayHeaderTable(string InstrumentCode, string Type)
        {
            try
            {               
                DataTable DT = new DataTable();
                DT = BL.ToolMasterSelect1("SelectHd", InstrumentCode, "");
                if (DT.Rows.Count > 0)
                {

                    TxtToolNo.Text = DT.Rows[0]["ToolNo"].ToString();
                    TxtToolName.Text = DT.Rows[0]["ToolName"].ToString();
                    Txtcuttingland.Text = DT.Rows[0]["Cuttingland"].ToString();
                        TxtCuttinglandmin.Text = DT.Rows[0]["Cuttinglandmin"].ToString();
                        TxtCuttingLandavailabale.Text = DT.Rows[0]["Cuttinglandavailable"].ToString();
                        Txttonnage.Text = DT.Rows[0]["Tonnage"].ToString();
                        Txtpunchheight.Text = DT.Rows[0]["punchhght"].ToString();
                        TxtToollife.Text = DT.Rows[0]["Toollife"].ToString();
                        TxtpunchMin.Text = DT.Rows[0]["punchhghtmin"].ToString();
                        txtheghtavail.Text = DT.Rows[0]["punchhghtavailable"].ToString();
                        Cmptooltype.Text = DT.Rows[0]["Tooltype"].ToString();
                        Txtshutheght.Text = DT.Rows[0]["Shuthght"].ToString();
                        TxtSerFreq.Text = DT.Rows[0]["serviceFrq"].ToString();
                        Txtstroke.Text = DT.Rows[0]["piecesperstroke"].ToString();
                        txtownedBy.Text = DT.Rows[0]["ownedby"].ToString();
                        txtManDate.Text = DT.Rows[0]["ManufacturedDate"].ToString();
                        Txtpunch.Text = DT.Rows[0]["Estimatedpunch"].ToString();
                        TxtDie.Text = DT.Rows[0]["EstimatedDie"].ToString();
                        TxtItemCode.Text = DT.Rows[0]["Itemcode"].ToString();
                        TxtItemName.Text = DT.Rows[0]["ItemName"].ToString();
                        Txtsupgroup.Text = DT.Rows[0]["SubGroup"].ToString();
                        TxtsubGroupName.Text = DT.Rows[0]["SubGroupName"].ToString();
                       // TxtItemName.Text=SW.SWGet_Name("ItemName","Tbl_ItemHd","ItemCode",DT.Rows[0]["Itemcode"].ToString());

                        TxtOD.Text = DT.Rows[0]["TOOLOD"].ToString();
                        TxtID.Text = DT.Rows[0]["TOOLID"].ToString();
                        TxtSplitOD.Text = DT.Rows[0]["SPLITMAXOD"].ToString();
                        TxtSplitThick.Text = DT.Rows[0]["SPLITTHICK"].ToString();
                        TxtNoofSplit.Text = DT.Rows[0]["NOOFSPLITS"].ToString();
                        TxtDia.Text = DT.Rows[0]["DIA"].ToString();
                        TxtThk.Text = DT.Rows[0]["THK"].ToString();
                        TxtPitch.Text = DT.Rows[0]["PITCH"].ToString();
                        TxtDepth.Text = DT.Rows[0]["DEPTH"].ToString();
                        TxtGap.Text = DT.Rows[0]["GAP"].ToString();
                }              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Codegen()
        {
            //DataTable dt = new DataTable();
            //dt = BL.SelectInstrumentMaster("","MaxIncNo","");
            //if (dt.Rows.Count > 0)
            //{
            //    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        TxtInsNo.Text ="I"+"0001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            //    }
            //    else
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        TxtInsNo.Text ="I"+""+ Convert.ToString(String.Format("{0:D4}", incno + 1));
            //    }
            //}
        }
     
        private void InsertTable(string Type)
        {
           
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtToolNo.Text;
            String com1 = TxtItemCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ToolNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Machinecode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdFixture.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ToolNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(com1);
                DRow["Machinecode"] = Convert.ToString(GrdFixture.Rows[i].Cells[0].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.ToolMaster1(TxtToolNo.Text, TxtToolName.Text, TxtCuttinglandmin.Text, Txtcuttingland.Text, TxtCuttingLandavailabale.Text, 
                Txttonnage.Text, TxtpunchMin.Text, Txtpunchheight.Text, txtheghtavail.Text,
                txtManDate.Text, TxtToollife.Text, Cmptooltype.Text, Txtshutheght.Text, MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtownedBy.Text,
              Txtstroke.Text, Txtpunch.Text, TxtDie.Text, TxtSerFreq.Text, Type, DtAllocate, TxtItemCode.Text,
              TxtItemName.Text, Txtsupgroup.Text, TxtsubGroupName.Text, TxtOD.Text, TxtID.Text,
              TxtSplitOD.Text, TxtSplitThick.Text, TxtNoofSplit.Text, TxtDia.Text, TxtThk.Text,
              TxtPitch.Text, TxtDepth.Text, TxtGap.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);
                SW.SetFunctionalrights("Production", "Tool Master");
               // TxtItemcode.ReadOnly = false;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                GrdFixture.Rows.Clear();
                SW.SWCntrlsClear(this);
               // TxtItemcode.Focus();
               // Codegen();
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
                SW.SetFunctionalrights("Production", "Tool Master");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_ToolMasterhd", "ToolNo", TxtToolNo.Text) == false)
                    {
                        TxtToolNo.Clear();
                        return;
                    }
                    else
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdFixture))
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
                else if (StrAction == "Delete")
                {
                    Type = "Delete";
                   // DeleteTable();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void DeleteTable()
        //{
        //    try
        //    {
        //        string InstrumentCode = TxtItemcode.Text;
        //        SqlConnection con;
        //        con = SW.SwotConnection();
        //        con.Open();
        //        DataTable DT = new DataTable();
        //        DT = BL.SelectInstrumentMaster(InstrumentCode, "Delete","");
        //        con.Close();
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                  
                    SW.SWFormButtonStatus(this, StrAction);
                  //  TxtItemcode.ReadOnly = false;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    SW.SetFunctionalrights("Production", "Tool Master");
                    StrAction = "Save";
                    Txtcuttingland.Focus();
                    FillGrid();
                    GrdFixture.Rows.Clear();

                    //Codegen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSInstCode.Clear();
              //  TxtsItemCode.Clear();
               // TxtsItemName.Clear();
                FillGrid();
                TxtSInstCode.Focus();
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
                    SW.SWCntrlsClear(this);
                  //  GrdIns.Rows.Count = 1;
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Production", "Tool Master");
                    SW.SWFormButtonStatus(this, "Cancel");
                   // Codegen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {                        
                        SW.SWCntrlsClear(this);
                     //   GrdIns.Rows.Count = 1;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
           
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
           
        }

        private void TxtSInstCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ToolNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInstCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInstCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSInstCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToolNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtSInstCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToolNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtSInstCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSInstCode.Text != "")
                {
                    GrdGauge.Rows.Count = 1;
                    DataTable Dt = new DataTable();
                  //  if (TxtSInstCode.Text == "")
                  //  {
                        Dt = BL.ToolMasterSelect1("Select", FrmView.listvar, "");
                   // }
                    //else
                    //{
                    //    DS = BL.SelectInstrumentMasterDS("SelectInsItem", FrmView.listvar, TxtsItemCode.Text);
                    //}
                    int row = Dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdGauge.Rows.Add();
                            GrdGauge[i + 1, 1] = Dt.Rows[i]["ToolNo"].ToString();
                            GrdGauge[i + 1, 2] = Dt.Rows[i]["ToolName"].ToString();
                            //GrdGauge[i + 1, 3] = Dt.Rows[i]["MachineCode"].ToString();
                            GrdGauge[i + 1, 4] = Dt.Rows[i]["Itemcode"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdGauge);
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
                            
        private void Txtleastcount_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtToollife.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFreqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtCuttinglandmin.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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

        private void ChkReject_CheckedChanged(object sender, EventArgs e)
        {
          
            //if (ChkReject.Checked == true)
            //{
                
            //    Txtstroke.Visible = true;
            //    lblreason.Visible = true;
            //}
            //else
            //{
                
            //    Txtstroke.Visible = false;
            //    lblreason.Visible = false;
            //}
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
           // e.Handled = true;
        }

        private void TxtInsNo_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtInsNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsItemName_Enter(object sender, EventArgs e)
        {
          //  label6.Visible = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtsItemName_Leave(object sender, EventArgs e)
        {
            try
            {
               // label6.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsItemName_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtsItemCode.Text != "")
            //    {
            //      //  GrdIns.Rows.Count = 1;
            //        DataSet DS = new DataSet();
            //        if (TxtSInstCode.Text == "")
            //        {
            //            DS = BL.SelectInstrumentMasterDS("SelectItem", "", FrmView.listvar);
            //        }
            //        else
            //        {
            //            DS = BL.SelectInstrumentMasterDS("SelectInsItem", TxtSInstCode.Text, FrmView.listvar);
            //        }
            //        int row = DS.Tables[0].Rows.Count;
            //        if (row > 0)
            //        {
            //           // for (int i = 0; i < row; i++)
            //          //  {
            //            //    GrdIns.Rows.Add();
            //            //    GrdIns[i + 1, 1] = DS.Tables[0].Rows[i]["InstrumentCode"].ToString();
            //            //    GrdIns[i + 1, 2] = DS.Tables[0].Rows[i]["InstrumentName"].ToString();
            //            //    GrdIns[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
            //            //    GrdIns[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
            //            //    GrdIns[i + 1, 5] = DS.Tables[0].Rows[i]["Range"].ToString();
            //            //    GrdIns[i + 1, 6] = DS.Tables[0].Rows[i]["CardNo"].ToString();
            //            //    GrdIns[i + 1, 7] = DS.Tables[0].Rows[i]["IsStandard"].ToString();
            //            //    GrdIns[i + 1, 8] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
            //            //    GrdIns[i + 1, 9] = DS.Tables[0].Rows[i]["CaliFrqNo"].ToString();
            //            //    GrdIns[i + 1, 10] = DS.Tables[0].Rows[i]["CaliFrqType"].ToString();
            //            //    GrdIns[i + 1, 11] = DS.Tables[0].Rows[i]["Make"].ToString();
            //            //    GrdIns[i + 1, 12] = DS.Tables[0].Rows[i]["Location"].ToString();
            //            //    GrdIns[i + 1, 13] = DS.Tables[0].Rows[i]["Reject"].ToString();
            //            //    GrdIns[i + 1, 14] = DS.Tables[0].Rows[i]["Reason"].ToString();
            //            //}
            //            //SW.SWRowHeaderNocomp(GrdIns);
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdIns_MouseClick(object sender, MouseEventArgs e)
        {
            //try
            //{
            //    if ( GrdIns.MouseRow > 0)
            //      {
            //        int Selectedrow =  GrdIns.Row;
            //        if (Selectedrow >= 1)
            //        {
            //            if (Convert.ToString(GrdIns[Selectedrow, 1]) != "")
            //            {
            //                if (GrdIns.ColSel == 15)
            //                {
            //                        StrAction = "Update";
            //                        BtnSubmit.Text = "&Update";
            //                       SW.SetFunctionalrights("Tool", "Tool Master");
            //                        SW.SWFormButtonStatus(this, StrAction);
            //                        TxtToolNo.Text = Convert.ToString(GrdIns[Selectedrow, 1]);
            //                        Txtcuttingland.Text = Convert.ToString(GrdIns[Selectedrow, 2]);
            //                        DisplayHeaderTable(TxtToolNo.Text, "Select");
            //                        DisplayDtTable(TxtToolNo.Text);
            //                        TbInstrument.SelectedTab = Add;
            //                        //TxtItemcode.ReadOnly = true;
            //                        SW.SWFormButtonStatus(this, "Update");
            //                        //FillGrid();
            //                      //  TxtItemName.Focus();
            //                    }
            //                   else if (GrdIns.ColSel == 16)
            //                    {
            //                        StrAction = "Delete";
            //                       SW.SetFunctionalrights("Tool", "Tool Master");
            //                        SW.SWFormButtonStatus(this, StrAction);
            //                       if (MdlAuto.StrDelete == "0")
            //                        {
            //                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
            //                            return;
            //                        }

            //                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //                        {
            //                            String StrDeleteErrorResult;
            //                            DataTable DeleteDtData = new DataTable();
            //                            DeleteDtData = BL.SelectInstrumentMaster(Convert.ToString(GrdIns[Selectedrow, 1]), "Delete","");

            //                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                            if (StrDeleteErrorResult == "547")
            //                            {
            //                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                            }
            //                            else if (StrDeleteErrorResult == "No Error")
            //                            {
            //                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                                TxtSInstCode.Clear();
            //                                TxtsItemCode.Clear();
            //                                FillGrid();
            //                                //Codegen();
            //                            }
            //                            else
            //                            {
            //                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                            }
                                       
            //                        }
            //                    }

            //                }
            //            }
            //        }
                  
            //    }
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void Btnexport_Click(object sender, EventArgs e)
        {

        ////    SaveFileDialog sfd = new SaveFileDialog();
        ////    sfd.Filter = "Excel (*.xls)|*.xls";
        ////    if (sfd.ShowDialog() == DialogResult.OK)
        ////    {
        ////        GrdIns.Cols[15].Visible = false;
        ////        GrdIns.Cols[16].Visible = false;
        ////        GrdIns.Cols[5].Visible = true;
        ////        GrdIns.Cols[6].Visible = true;
        ////        GrdIns.Cols[7].Visible = true;
        ////        GrdIns.Cols[8].Visible = true;
        ////        GrdIns.Cols[9].Visible = true;
        ////        GrdIns.Cols[10].Visible = true;
        ////        GrdIns.Cols[11].Visible = true;
        ////        GrdIns.Cols[12].Visible = true;
        ////        GrdIns.Cols[13].Visible = true;
        ////        GrdIns.Cols[14].Visible = true;
        ////        GrdIns.Cols[17].Visible = false;
        ////        GrdIns.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
        ////        System.Diagnostics.Process.Start(sfd.FileName);
        ////        GrdIns.Cols[15].Visible = true;
        ////        GrdIns.Cols[16].Visible = true;
        ////        GrdIns.Cols[5].Visible = false;
        ////        GrdIns.Cols[6].Visible = false;
        ////        GrdIns.Cols[7].Visible = false;
        ////        GrdIns.Cols[8].Visible = false;
        ////        GrdIns.Cols[9].Visible = false;
        ////        GrdIns.Cols[10].Visible = false;
        ////        GrdIns.Cols[11].Visible = false;
        ////        GrdIns.Cols[12].Visible = false;
        ////        GrdIns.Cols[13].Visible = false;
        ////        GrdIns.Cols[14].Visible = false;
                
        ////    }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdFixture_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFixture.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                    FrmV.Show(this);
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFixture_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFixture.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdFixture.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFixture_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblDelRow.Visible = false;

                LblInsRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFixture_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFixture, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdFixture.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                        FrmV.Show(this);
                    }
                   
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdFixture);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdFixture.Rows.Insert(GrdFixture.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFixture);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFixture_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFixture);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGauge_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {

                if (GrdGauge.MouseRow > 0)
                {

                    //for (int i = 0; i < GrdGauge.Rows.Count - 1; i++)
                    //{
                    int Selectedrow = GrdGauge.Row;
                    if (Selectedrow >= 1)
                    {


                        if (Convert.ToString(GrdGauge[Selectedrow, 1]) != "")
                        {
                            if (GrdGauge.ColSel == 16)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                SW.SetFunctionalrights("Production", "Tool Master");
                                SW.SWFormButtonStatus(this, StrAction);
                                TxtToolNo.Text = Convert.ToString(GrdGauge[Selectedrow, 1]);
                                TxtToolName.Text = Convert.ToString(GrdGauge[Selectedrow, 2]);
                                DisplayHeaderTable(TxtToolNo.Text, "SelectHd");
                                DisplayDtTable(TxtToolNo.Text);
                                TxtToolNo.ReadOnly = true;
                                TbInstrument.SelectedTab = Add;
                                // SW.SWFormButtonStatus(this, "Update");
                                TxtToolNo.ReadOnly = true;
                                TxtToolName.Focus();
                            }
                            else if (GrdGauge.ColSel == 17)
                            {
                                StrAction = "Delete";


                                SW.SetFunctionalrights("Production", "Tool Master");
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
                                    DeleteDtData = BL.ToolMasterSelect1("Delete", Convert.ToString(GrdGauge[Selectedrow, 1]), "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSInstCode.Clear();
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
                    // }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtManDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtManDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtManDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (txtManDate.Text != "")
                {
                    if (txtManDate.Text.Length < 10)
                    {
                        SW.IsDate(txtManDate.Text);
                        txtManDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtManDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtManDate);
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

        private void Txttonnage_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Txttonnage.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtshutheght_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Txtshutheght.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtstroke_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Txtstroke.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void TxtItemCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void Txtsupgroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Subgroupcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsupgroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Subgroupcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void Txtsupgroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Subgroupcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolMaster");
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

        private void Txtsupgroup_Enter(object sender, EventArgs e)
        {

        }
    }
}
