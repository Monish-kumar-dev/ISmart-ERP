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
    public partial class FrmInstrument : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
      
        public FrmInstrument()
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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
              //  LblF1.Visible = true;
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
              //  LblF1.Visible = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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
             
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SetFunctionalrights("Quality", "Instrument");
                SW.SWFormButtonStatus(this, "Save");
                TxtReason.Visible = false;
                lblreason.Visible = false;
                //FillGrid();
                TxtInsName.Focus();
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
                //GrdIns.Rows.Count = 1;
            DataSet DS = new DataSet();
          
            //GrdIns.DataSource = null;
            DS.Tables.Clear();
            DS = BL.SelectInstrumentMasterDS("Fill", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = DS.Tables[0].Rows.Count;
                     
            if (row > 0)
            {
               /* for (int i = 0; i < row; i++)
                {
                    GrdIns.Rows.Add();
                    GrdIns[i+ 1, 1] = DS.Tables[0].Rows[i]["InstrumentCode"].ToString();
                    GrdIns[i + 1, 2] = DS.Tables[0].Rows[i]["InstrumentName"].ToString();
                    GrdIns[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdIns[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                    //GrdIns[i + 1, 5] = DS.Tables[0].Rows[i]["Range"].ToString();
                    //GrdIns[i + 1, 6] = DS.Tables[0].Rows[i]["CardNo"].ToString();
                    //GrdIns[i + 1, 7] = DS.Tables[0].Rows[i]["IsStandard"].ToString();
                    //GrdIns[i + 1, 8] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
                    //GrdIns[i + 1, 9] = DS.Tables[0].Rows[i]["CaliFrqNo"].ToString();
                    //GrdIns[i + 1, 10] = DS.Tables[0].Rows[i]["CaliFrqType"].ToString();
                    //GrdIns[i + 1, 11] = DS.Tables[0].Rows[i]["Make"].ToString();
                    //GrdIns[i + 1, 12] = DS.Tables[0].Rows[i]["Location"].ToString();
                    //GrdIns[i + 1, 13] = DS.Tables[0].Rows[i]["Reject"].ToString();
                    //GrdIns[i + 1, 14] = DS.Tables[0].Rows[i]["Reason"].ToString();
                } */           
                
                GrdIns.DataSource = DS.Tables[0];

                SW.SWRowHeaderNocomp(GrdIns);

            }
            else
            {
                GrdIns.DataSource = DS.Tables[0];
                GrdIns.Refresh();
            }
        }

        private void FillGrid1()
        {
            //GrdIns.Rows.Count = 1;
            DataSet DS = new DataSet();

            //GrdIns.DataSource = null;
            DS.Tables.Clear();
            DS = BL.SelectInstrumentMasterDS("Fill1", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = DS.Tables[0].Rows.Count;

            if (row > 0)
            {
                /* for (int i = 0; i < row; i++)
                 {
                     GrdIns.Rows.Add();
                     GrdIns[i+ 1, 1] = DS.Tables[0].Rows[i]["InstrumentCode"].ToString();
                     GrdIns[i + 1, 2] = DS.Tables[0].Rows[i]["InstrumentName"].ToString();
                     GrdIns[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                     GrdIns[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                     //GrdIns[i + 1, 5] = DS.Tables[0].Rows[i]["Range"].ToString();
                     //GrdIns[i + 1, 6] = DS.Tables[0].Rows[i]["CardNo"].ToString();
                     //GrdIns[i + 1, 7] = DS.Tables[0].Rows[i]["IsStandard"].ToString();
                     //GrdIns[i + 1, 8] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
                     //GrdIns[i + 1, 9] = DS.Tables[0].Rows[i]["CaliFrqNo"].ToString();
                     //GrdIns[i + 1, 10] = DS.Tables[0].Rows[i]["CaliFrqType"].ToString();
                     //GrdIns[i + 1, 11] = DS.Tables[0].Rows[i]["Make"].ToString();
                     //GrdIns[i + 1, 12] = DS.Tables[0].Rows[i]["Location"].ToString();
                     //GrdIns[i + 1, 13] = DS.Tables[0].Rows[i]["Reject"].ToString();
                     //GrdIns[i + 1, 14] = DS.Tables[0].Rows[i]["Reason"].ToString();
                 } */

                GrdIns.DataSource = DS.Tables[0];

                SW.SWRowHeaderNocomp(GrdIns);

            }
            else
            {
                GrdIns.DataSource = DS.Tables[0];
                GrdIns.Refresh();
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
                    case "Instrument":
                        if (TxtsItemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct InstrumentCode,InstrumentName from Tbl_Instrument", "Instrument", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.InstrumentCode,a.InstrumentName from Tbl_Instrument a,Tbl_InstrumentDt b where  a.InstrumentCode=b.InsCode and b.ItemCode='" + TxtsItemCode.Text + "' ", "Instrument", "a.InstrumentCode", "a.InstrumentName", this, "where", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Part":
                        //SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd  where SubGroup='TE' and MainGroup='IN' and ItemCode not in(Select Distinct ItemCode from Tbl_InstrumentDt)", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                       //SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd  where  MainGroup='IN' and ItemCode not in(Select Distinct ItemCode from Tbl_InstrumentDt)", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                     //   SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd  where  1=1 ", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                     break;
                    case "Supplier":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_vendorhd where 1=1 and partytype='Supplier'", "Supplier", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        if (TxtSInstCode.Text == "")
                        {
                            SW.SWComSearch("select distinct  a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_InstrumentDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct  a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_InstrumentDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.InsCode='" + TxtSInstCode.Text + "'", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Instrument":
                        TxtSInstCode.Text = FrmView.listvar;                      
                        break;
                    case "Part":
                        int RowCount = GrdFixture.RowCount;
                        if ((GrdFixture.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                RowCount = GrdFixture.RowCount;
                                GrdFixture.Rows.Add();
                                GrdFixture.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdFixture.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GrdFixture.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GrdFixture.Rows[RowCount].Cells[2].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.Rows[RowCount].Cells[2];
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
                                GrdFixture.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GrdFixture.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                GrdFixture.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GrdFixture.CurrentRow.Cells[2].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Part Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Supplier":
                        int RowCount1 = GrdFixture.RowCount;
                        if ((GrdFixture.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                RowCount1 = GrdFixture.RowCount;
                                GrdFixture.Rows.Add();
                                GrdFixture.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GrdFixture.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                                //GrdFixture.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GrdFixture.Rows[RowCount1].Cells[0].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.Rows[RowCount1].Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("This Supplier Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                GrdFixture.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdFixture.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                //  GrdFixture.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GrdFixture.CurrentRow.Cells[0].Selected = true;
                                GrdFixture.CurrentCell = GrdFixture.CurrentRow.Cells[0];
                            }
                            else
                            {
                                MessageBox.Show("This Supplier Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;


                    case "Item":
                        TxtsItemCode.Text = FrmView.listvar;
                        //TxtsItemName.Text = FrmView.ListSubVar;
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

        private void DisplayHeaderTable(string InstrumentCode, string Type)
        {
            try
            {               
                DataTable DT = new DataTable();
                DT = BL.SelectInstrumentMaster(InstrumentCode, "Select","");
                if (DT.Rows.Count > 0)
                {

                        TxtInsNo.Text = DT.Rows[0]["InstrumentCode"].ToString();
                        TxtInsName.Text = DT.Rows[0]["InstrumentName"].ToString();
                      //  TxtItemcode.Text = DT.Rows[0]["ItemCode"].ToString();
                     //   TxtItemName.Text =SW.SWGet_Name("ItemName", "Tbl_ItemHd","Itemcode",DT.Rows[0]["ItemCode"].ToString());
                        TxtRange.Text = DT.Rows[0]["Range"].ToString();
                        TxtCardno.Text = DT.Rows[0]["CardNo"].ToString();
                        TxtStandard.Text = DT.Rows[0]["IsStandard"].ToString();
                        Txtleastcount.Text = DT.Rows[0]["LeastCount"].ToString();
                        TxtFreqno.Text = DT.Rows[0]["CaliFrqNo"].ToString();
                        CboType.Text = DT.Rows[0]["CaliFrqType"].ToString();
                        TxtMake.Text = DT.Rows[0]["Make"].ToString();
                        TxtLocation.Text = DT.Rows[0]["Location"].ToString();
                        Double dChkRejectFlag;
                        dChkRejectFlag = Convert.ToDouble(DT.Rows[0]["Reject"].ToString());
                        if (Convert.ToDouble(dChkRejectFlag) == Convert.ToDouble("1.0"))
                        {
                            ChkReject.Checked = true;
                            TxtReason.Visible = true;
                        }
                        else
                        {
                            ChkReject.Checked = false;
                            TxtReason.Visible = false;
                        }
                        TxtReason.Text = DT.Rows[0]["Reason"].ToString();
                        TxtCalibrationLab.Text = DT.Rows[0]["CalibrationLab"].ToString();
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
            //dt = BL.SelectInstrumentMaster("", "MaxIncNo", "");
            //if (dt.Rows.Count > 0)
            //{
            //    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        TxtInsNo.Text = "I" + "0001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            //    }
            //    else
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        TxtInsNo.Text = "I" + "" + Convert.ToString(String.Format("{0:D4}", incno + 1));
            //    }
            //}
        }
     
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtInsNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InsCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdFixture.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["InsCode"] = Convert.ToString(com);
                DRow["SupCode"] = Convert.ToString(GrdFixture.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdFixture.Rows[i].Cells[2].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            if (TxtFreqno.Text == "")
            {
                TxtFreqno.Text = "0";
            }
            Double dChkRejectFlag;
            if (ChkReject.Checked == true)
            {
                dChkRejectFlag = 1.0;
                TxtReason.Visible = true;
            }
            else
            {
                dChkRejectFlag = 0.0;
                TxtReason.Visible = false;
            }
            DtInsert = BL.InstrumentMaster(TxtInsNo.Text, TxtInsName.Text, "", DtAllocate, TxtRange.Text, TxtCardno.Text, TxtStandard.Text, Txtleastcount.Text,
            TxtFreqno.Text, CboType.Text, TxtMake.Text, TxtLocation.Text, dChkRejectFlag, TxtReason.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtCalibrationLab.Text, TxtWearLimit.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "Instrument");
                SW.SWFormButtonStatus(this, StrAction);
               
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                GrdFixture.Rows.Clear();
              //  TxtItemcode.Focus();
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
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Instrument");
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
                    if (SW.ChkRepeatData("Tbl_Instrument", "InstrumentCode", TxtInsNo.Text)==false)
                    {
                        TxtInsNo.Clear();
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
                    DeleteTable();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DeleteTable()
        {
            //try
            //{
            //   // string InstrumentCode = TxtItemcode.Text;
            //    SqlConnection con;
            //    con = SW.SwotConnection();
            //    con.Open();
            //    DataTable DT = new DataTable();
            //   // DT = BL.SelectInstrumentMaster(InstrumentCode, "Delete","");
            //    con.Close();
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Instrument");
                    SW.SWFormButtonStatus(this, StrAction);
                 //   TxtItemcode.ReadOnly = false;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtInsName.Focus();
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
                TxtsItemCode.Clear();
                TxtsItemName.Clear();
                FillGrid1();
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
                    if (GrdIns.Rows.Count > 1)
                    {
                        SW.SWCntrlsClear(this);
                        //GrdIns.Rows.Count = 1;
                        StrAction = "Save";
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        GrdFixture.Rows.Clear();
                        FillGrid();
                        StrAction = "Cancel";
                        SW.SetFunctionalrights("Quality", "Instrument");
                        SW.SWFormButtonStatus(this, "Cancel");
                        BtnFirst.Visible = true;
                        BtnLast.Visible = true;
                        BtnPrevious.Visible = true;
                        BtnNext.Visible = true;
                        // Codegen();
                    }
                    else
                    {
                        FillGrid();
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;

                    }
                }

                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //GrdIns.Rows.Count = 1;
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
                Callsearch("Instrument");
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
                        Callsearch("Instrument");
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

        private void TxtSInstCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Instrument");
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

        private void TxtSInstCode_TextChanged(object sender, EventArgs e)
        {
           /* try
            {
                if (TxtSInstCode.Text != "")
                {
                    //GrdIns.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    if (TxtsItemCode.Text == "")
                    {
                        DS = BL.SelectInstrumentMasterDS("SelectItem", FrmView.listvar,"", CurrentPageIndex.ToString(), CmbPageSize.Text);
                    }
                    else
                    {
                        DS = BL.SelectInstrumentMasterDS("SelectInsItem", FrmView.listvar, TxtsItemCode.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
                    }
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdIns.Rows.Add();
                        //    GrdIns[i + 1, 1] = DS.Tables[0].Rows[i]["InstrumentCode"].ToString();
                        //    GrdIns[i + 1, 2] = DS.Tables[0].Rows[i]["InstrumentName"].ToString();
                        //    GrdIns[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        //    GrdIns[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        //}
                        GrdIns.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNocomp(GrdIns);
                    }
                    else
                    {
                        GrdIns.DataSource = DS.Tables[0];
                        GrdIns.Refresh();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }*/

        }
                            
        private void Txtleastcount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Txtleastcount.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFreqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtFreqno.Text, e);
            }
            catch (Exception ex)
            {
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

        private void ChkReject_CheckedChanged(object sender, EventArgs e)
        {
          
            if (ChkReject.Checked == true)
            {
                
                TxtReason.Visible = true;
                lblreason.Visible = true;
            }
            else
            {
                
                TxtReason.Visible = false;
                lblreason.Visible = false;
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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

        private void TxtsItemName_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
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

        private void TxtsItemName_Leave(object sender, EventArgs e)
        {
            try
            {
                label6.Visible = false;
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
            try
            {
                if (TxtsItemName.Text != "")
                {
                    //GrdIns.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    if (TxtSInstCode.Text == "")
                    {
                        DS = BL.SelectInstrumentMasterDS("SelectItem1", "", FrmView.listvar, CurrentPageIndex.ToString(), CmbPageSize.Text);
                    }
                    else
                    {
                        DS = BL.SelectInstrumentMasterDS("SelectInsItem", TxtSInstCode.Text, FrmView.listvar, CurrentPageIndex.ToString(), CmbPageSize.Text);
                    }
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdIns.Rows.Add();
                        //    GrdIns[i + 1, 1] = DS.Tables[0].Rows[i]["InstrumentCode"].ToString();
                        //    GrdIns[i + 1, 2] = DS.Tables[0].Rows[i]["InstrumentName"].ToString();
                        //    GrdIns[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        //    GrdIns[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        //}
                        GrdIns.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNocomp(GrdIns);
                    }
                    else
                    {
                        GrdIns.DataSource = DS.Tables[0];
                        GrdIns.Refresh();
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
        public void DisplayDtTable(String FixCode)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectInstrumentMaster(TxtInsNo.Text, "SelectDt", "");
                if (dt.Rows.Count > 0)
                {
                    GrdFixture.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdFixture.Rows.Add();
                        GrdFixture.Rows[i].Cells[0].Value = dt.Rows[i]["PartyCode"].ToString();
                        GrdFixture.Rows[i].Cells[1].Value = SW.SWGet_Name("PartyName", "Tbl_vendorhd", "PartyCode", dt.Rows[i]["PartyCode"].ToString());
                        GrdFixture.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdFixture.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdFixture.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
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
                            if (GrdIns.ColSel == 15)
                            {
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    SW.SetFunctionalrights("Quality", "Instrument");
                                    SW.SWFormButtonStatus(this, StrAction);
                                    TxtInsNo.Text = Convert.ToString(GrdIns[Selectedrow, 1]);
                                    TxtInsName.Text = Convert.ToString(GrdIns[Selectedrow, 2]);
                                    DisplayHeaderTable(TxtInsNo.Text, "Select");
                                    DisplayDtTable(TxtInsNo.Text);
                                    TbInstrument.SelectedTab = Add;
                                    SW.SWFormButtonStatus(this, "Update");
                                }
                               else if (GrdIns.ColSel == 16)
                                {
                                    StrAction = "Delete";
                                    SW.SetFunctionalrights("Quality", "Instrument");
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
                                        DeleteDtData = BL.SelectInstrumentMaster(Convert.ToString(GrdIns[Selectedrow, 1]), "Delete","");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSInstCode.Clear();
                                            TxtsItemCode.Clear();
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

        private void Btnexport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdIns.Cols[15].Visible = false;
                GrdIns.Cols[16].Visible = false;
                GrdIns.Cols[5].Visible = true;
                GrdIns.Cols[6].Visible = true;
                GrdIns.Cols[7].Visible = true;
                GrdIns.Cols[8].Visible = true;
                GrdIns.Cols[9].Visible = true;
                GrdIns.Cols[10].Visible = true;
                GrdIns.Cols[11].Visible = true;
                GrdIns.Cols[12].Visible = true;
                GrdIns.Cols[13].Visible = true;
                GrdIns.Cols[14].Visible = true;
                GrdIns.Cols[17].Visible = false;
                GrdIns.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
                GrdIns.Cols[15].Visible = true;
                GrdIns.Cols[16].Visible = true;
                GrdIns.Cols[5].Visible = false;
                GrdIns.Cols[6].Visible = false;
                GrdIns.Cols[7].Visible = false;
                GrdIns.Cols[8].Visible = false;
                GrdIns.Cols[9].Visible = false;
                GrdIns.Cols[10].Visible = false;
                GrdIns.Cols[11].Visible = false;
                GrdIns.Cols[12].Visible = false;
                GrdIns.Cols[13].Visible = false;
                GrdIns.Cols[14].Visible = false;
                
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdFixture_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdFixture_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdFixture_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdFixture_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void GrdFixture_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdFixture_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFixture.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
                    FrmV.Show(this);
                }
                if (GrdFixture.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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

        private void GrdFixture_CellEnter_1(object sender, DataGridViewCellEventArgs e)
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

        private void GrdFixture_CellLeave_1(object sender, DataGridViewCellEventArgs e)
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

        private void GrdFixture_KeyDown_1(object sender, KeyEventArgs e)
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
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
                        FrmV.Show(this);
                    }
                    if (GrdFixture.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InstrumentMas");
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
        private void CalculateTotalPages(int PageSize)
        {
            DataSet DS = new DataSet();
            //dt = BL.SelectTenSch("FillGrid", "", MdlAuto.StrAccYear, "", "", "", "", "", "");
            DS = BL.SelectInstrumentMasterDS("Fill1", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int rowCount = DS.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }


        }
        private void GrdFixture_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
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

        private void TxtWearLimit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtWearLimit.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdIns.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdIns.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid();
                }
            }
            else
            {
                MessageBox.Show("PageNumber Should Not be Empty");
            }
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

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void GrdIns_Click(object sender, EventArgs e)
        {

        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void TxtsItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {
                
                    DataSet DS = new DataSet();

                    DS = BL.SelectInstrumentMasterDS("Get", TxtSInstCode.Text, TxtsItemCode.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
                   
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdIns.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNocomp(GrdIns);
                    }
                    else
                    {
                        GrdIns.DataSource = DS.Tables[0];
                        GrdIns.Refresh();
                    }
 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsItemCode_DoubleClick(object sender, EventArgs e)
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

        private void TxtsItemCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtsItemCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInsNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsNo.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_Instrument", "InstrumentCode", TxtInsNo.Text) == false)
                    {
                        TxtInsNo.Text = "";
                        TxtInsNo.Focus();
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

        private void TxtInsNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInsNo.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    //if (SW.ChkRepeatData("Tbl_Gauge", "GaugeCode", TxtGaugecode.Text) == false)
                    //{
                    //    TxtGaugecode.Text = "";
                    //    TxtGaugecode.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }




    }
}
