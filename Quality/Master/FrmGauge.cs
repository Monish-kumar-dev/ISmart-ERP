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
    public partial class FrmGauge : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult="";
         String sChkRejectFlag = "";
         private int CurrentPageIndex = 1;
         private int TotalPage = 0;
        

        public FrmGauge()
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

        private void FrmGauge_Load(object sender, EventArgs e)
        {
            try
            {
              
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SetFunctionalrights("Quality", "Gauge");
                SW.SWFormButtonStatus(this, "Save");
                TxtReason.Visible = false;
                lblReason.Visible = false;
                //CmbPageSize.Text = "10";
                //FillGrid();
                TxtGaugecode.Focus();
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
            try
            {
                DataTable dt = new DataTable();

                dt = BL.SelectGaugeMaster("", "Fill", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    GrdGauge.DataSource = dt;
                    //SW.SWRowHeaderNocomp1(GrdGauge);
                }
                else
                {
                    GrdGauge.DataSource = dt;
                    GrdGauge.Refresh();
                }
                
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            try
            {
                DataTable dt = new DataTable();

                dt = BL.SelectGaugeMaster("", "ShowAll", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    GrdGauge.DataSource = dt;
                    //SW.SWRowHeaderNocomp(GrdGauge);
                }
                else
                {
                    GrdGauge.DataSource = dt;
                    GrdGauge.Refresh();
                }
                //SW.SWRowHeaderNocomp(GrdGauge);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGauge_KeyPress(object sender, KeyPressEventArgs e)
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

        public void ChangeRecord(String StrAction)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtGaugecode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("GaugeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartyCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdFixture.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["GaugeCode"] = Convert.ToString(com);
                DRow["PartyCode"] = Convert.ToString(GrdFixture.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdFixture.Rows[i].Cells[2].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String sChkRejectFlag;
            if (ChkReject.Checked == true)
            {
                sChkRejectFlag = "1";
                TxtReason.Visible = true;
            }
            else
            {
                sChkRejectFlag = "0";
                TxtReason.Visible = false;
            }

            DtInsert = BL.GaugeMaster(TxtGaugecode.Text, TxtGaugename.Text, DtAllocate, TxtSpecifi.Text, TxtCardno.Text,
            TxtAcceptgo.Text, TxtNogo.Text, TxtFreqno.Text, CboType.Text, TxtMake.Text, TxtLocation.Text, TxtUsage.Text, sChkRejectFlag, TxtReason.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, Txtinc.Text, TxtCalibrationLab.Text, TxtWearLimit.Text, CmpWearLimit.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);          
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "Gauge");
                SW.SWFormButtonStatus(this, StrAction);
                TxtGaugecode.ReadOnly = false;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWCntrlsClear(this);
                GrdFixture.Rows.Clear();
                TxtGaugecode.Focus();
                FillGrid();
                //Codegen();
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
                    case "Gauge":
                        if (TxtSitemCode.Text == "")
                        {
                            SW.SWComSearch("select distinct GaugeCode,GaugeName from Tbl_Gauge   where 1=1", "Gauge", "GaugeCode", "GaugeName", this, "where", "Gauge No", "Gauge Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.GaugeCode,a.GaugeName from Tbl_Gauge a left join Tbl_GaugeDt b on a.GaugeCode=b.GaugeCode where itemCode='" + TxtSitemCode.Text + "' ", "Gauge", "a.GaugeCode", "a.GaugeName", this, "where", "Gauge No", "Gauge Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Part":
                        //SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd  where SubGroup='TE' and Maingroup='GA' and ItemCode not in(Select Distinct ItemCode from Tbl_GaugeDt)", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd  where  Maingroup='GA' and ItemCode not in(Select Distinct ItemCode from Tbl_GaugeDt)", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd where 1=1 ", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Supplier":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_vendorhd where 1=1 and partytype='Supplier'", "Supplier", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        if (TxtSGaugecode.Text == "")
                        {
                            SW.SWComSearch("select distinct  a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_GaugeDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct  a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_GaugeDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.GaugeCode='" + TxtSGaugecode.Text + "'", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "Gauge":
                        TxtSGaugecode.Text = FrmView.listvar;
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
                       //  TxtSitemCode.Text = FrmView.listvar;
                        TxtSitemCode.Text = FrmView.listvar;
                         TxtSItemName.Text = FrmView.ListSubVar;
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String GaugeCode, String Type)
        {
            try
            {                
                DataTable DT = new DataTable();
                DT = BL.SelectGaugeMaster(GaugeCode, "SelectGaugeHD", "");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        TxtGaugename.Text = DT.Rows[i]["GaugeName"].ToString();
                      //  TxtPartcode.Text = DT.Rows[i]["ItemCode"].ToString();
                      //  TxtPartname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        TxtSpecifi.Text = DT.Rows[i]["Specification"].ToString();
                        TxtCardno.Text = DT.Rows[i]["CardNo"].ToString();
                        TxtAcceptgo.Text = DT.Rows[i]["AcceptGo"].ToString();
                        TxtNogo.Text = DT.Rows[i]["NoGo"].ToString();
                        TxtFreqno.Text = DT.Rows[i]["CaliFrqNo"].ToString();
                        CboType.Text = DT.Rows[i]["CaliFrqType"].ToString();
                        TxtMake.Text = DT.Rows[i]["Make"].ToString();
                        TxtLocation.Text = DT.Rows[i]["Location"].ToString();
                        TxtUsage.Text = DT.Rows[i]["TypeUsage"].ToString();
                        TxtCalibrationLab.Text = DT.Rows[i]["CalibrationLab"].ToString();
                        TxtWearLimit.Text = DT.Rows[i]["Wearlimit"].ToString();
                        if (Convert.ToString(DT.Rows[i]["Reject"]).ToString() == "1")
                        {
                            ChkReject.Checked = true;
                            TxtReason.Visible = true;
                        }
                        else
                        {
                            ChkReject.Checked = false;
                            TxtReason.Visible = false;

                        }
                        TxtReason.Text = DT.Rows[i]["Reason"].ToString();
                        CmpWearLimit.Text = DT.Rows[i]["WarlimitRange"].ToString();
                    }
                }              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGauge_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Quality", "Gauge");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkReject_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkReject.Checked == true)
                {
                    sChkRejectFlag = "1";
                    TxtReason.Visible = true;
                    lblReason.Visible = true;
                }
                else
                {
                    sChkRejectFlag = "0";
                    TxtReason.Visible = false;
                    lblReason.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartcode_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    label1.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartcode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    label1.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void TxtPartcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii != 38 && ascii != 40)
                    {
                        e.Handled = true;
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
                TxtSGaugecode.Clear();
                TxtSitemCode.Clear();
                TxtSItemName.Clear();
                FillGrid1();
                TxtSGaugecode.Focus();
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
            //try
            //{
            //    if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != null)
            //    {
            //        if (GrdOperation.CurrentCell.ColumnIndex == 2)
            //        {
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";

            //            SW.SetFunctionalrights("Quality", "Gauge");
            //            SW.SWFormButtonStatus(this, StrAction);
            //            TxtGaugecode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
            //            TxtGaugename.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
            //            DisplayHeaderTable(TxtGaugecode.Text, "Select");
            //            TxtGaugecode.ReadOnly = true;
            //            TbGauge.SelectedTab = Add;
            //            // SW.SWFormButtonStatus(this, "Update");
            //            TxtGaugecode.ReadOnly = true;
            //            TxtGaugename.Focus();
            //        }
            //        else if (GrdOperation.CurrentCell.ColumnIndex == 3)
            //        {
            //            StrAction = "Delete";


            //            SW.SetFunctionalrights("Quality", "Gauge");
            //            SW.SWFormButtonStatus(this, StrAction);

            //            if (MdlAuto.StrDelete == "0")
            //            {
            //                MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
            //                return;
            //            }

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.SelectGaugeMaster(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Delete","");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSGaugecode.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
           
        }

        private void TxtSGaugecode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Gauge");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGaugecode_Enter(object sender, EventArgs e)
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

        private void TxtSGaugecode_Leave(object sender, EventArgs e)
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

        private void TxtSGaugecode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Gauge");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void TxtSGaugecode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Gauge");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void TxtSGaugecode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtGaugecode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGaugecode.Text != "" && (BtnSubmit.Text == "&Submit"))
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_Gauge", "GaugeCode", TxtGaugecode.Text))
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Gauge");
                    SW.SWFormButtonStatus(this, StrAction);
                    TxtGaugecode.ReadOnly = false;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtGaugecode.Focus();
                    FillGrid();
                 //   Codegen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGaugecode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtGaugecode.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_Gauge", "GaugeCode", TxtGaugecode.Text) == false)
                    {
                        TxtGaugecode.Text = "";
                        TxtGaugecode.Focus();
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

        private void TbGauge_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbGauge.SelectedTab.Text == "Edit")
                {
                    if (GrdGauge.Rows.Count > 1)
                    {
                        //GrdGauge.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        //GrdGauge.Rows.Count = 1;
                        StrAction = "Save";
                        //TxtPageNo.Text = "1";
                        GrdFixture.Rows.Clear();
                        FillGrid();
                        StrAction = "Cancel";
                        SW.SetFunctionalrights("Quality", "Instrument");
                        SW.SWFormButtonStatus(this, "Cancel");
                       
                    }
                    else
                    {
                        FillGrid();
                    }
                }

                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdGauge.Rows.Clear();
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

        private void TxtPartname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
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
            //dt = BL.SelectGaugeMaster("", "MaxIncNo","");
            //if (dt.Rows.Count > 0)
            //{
            //    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        Txtinc.Text = Convert.ToString(incno+1);
            //        TxtGaugecode.Text = "G" + "0001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            //    }
            //    else
            //    {
            //        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
            //        Txtinc.Text = Convert.ToString(incno + 1);
            //        TxtGaugecode.Text = "G" + "" + Convert.ToString(String.Format("{0:D4}", incno + 1));
            //    }
            //}
        }

        private void TxtGaugecode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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
        public void DisplayDtTable(String FixCode)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectGaugeMaster(TxtGaugecode.Text, "SelectDt", "");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {

            try
            {
                lblitemhelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
               lblitemhelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSitemCode_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdGauge.Cols[16].Visible = false;
                    GrdGauge.Cols[17].Visible = false;
                    GrdGauge.Cols[5].Visible = true;
                    GrdGauge.Cols[6].Visible = true;
                    GrdGauge.Cols[7].Visible = true;
                    GrdGauge.Cols[8].Visible = true;
                    GrdGauge.Cols[9].Visible = true;
                    GrdGauge.Cols[10].Visible = true;
                    GrdGauge.Cols[11].Visible = true;
                    GrdGauge.Cols[12].Visible = true;
                    GrdGauge.Cols[13].Visible = true;
                    GrdGauge.Cols[14].Visible = true;
                    GrdGauge.Cols[15].Visible = true;
                    GrdGauge.Cols[18].Visible = false;
                    GrdGauge.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                    GrdGauge.Cols[16].Visible = true;
                    GrdGauge.Cols[17].Visible = true;
                    GrdGauge.Cols[5].Visible = false;
                    GrdGauge.Cols[6].Visible = false;
                    GrdGauge.Cols[7].Visible = false;
                    GrdGauge.Cols[8].Visible = false;
                    GrdGauge.Cols[9].Visible = false;
                    GrdGauge.Cols[10].Visible = false;
                    GrdGauge.Cols[11].Visible = false;
                    GrdGauge.Cols[12].Visible = false;
                    GrdGauge.Cols[13].Visible = false;
                    GrdGauge.Cols[14].Visible = false;
                    GrdGauge.Cols[15].Visible = false;
                }
            
        }

        //private void GrdGauge_MouseClick(object sender, MouseEventArgs e)
        //{
        //    try
        //    {

        //        if (GrdGauge.MouseRow > 0)
        //        {

        //            //for (int i = 0; i < GrdGauge.Rows.Count - 1; i++)
        //            //{
        //                int Selectedrow = GrdGauge.Row;
        //                if (Selectedrow >= 1)
        //                {


        //                    if (Convert.ToString(GrdGauge[Selectedrow, 1]) != "")
        //                    {
        //                        if (GrdGauge.ColSel == 16)
        //                        {
        //                            StrAction = "Update";
        //                            BtnSubmit.Text = "&Update";

        //                            SW.SetFunctionalrights("Quality", "Gauge");
        //                            SW.SWFormButtonStatus(this, StrAction);
        //                            TxtGaugecode.Text = Convert.ToString(GrdGauge[Selectedrow, 1]);
        //                            TxtGaugename.Text = Convert.ToString(GrdGauge[Selectedrow, 2]);
        //                            DisplayHeaderTable(TxtGaugecode.Text, "SelectGaugeHD");
        //                            DisplayDtTable(TxtGaugecode.Text);
        //                            TxtGaugecode.ReadOnly = true;
        //                            TbGauge.SelectedTab = Add;
        //                            // SW.SWFormButtonStatus(this, "Update");
        //                            TxtGaugecode.ReadOnly = true;
        //                            TxtGaugename.Focus();
        //                        }
        //                        else if (GrdGauge.ColSel == 17)
        //                        {
        //                            StrAction = "Delete";


        //                            SW.SetFunctionalrights("Quality", "Gauge");
        //                            SW.SWFormButtonStatus(this, StrAction);

        //                            if (MdlAuto.StrDelete == "0")
        //                            {
        //                                MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
        //                                return;
        //                            }

        //                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //                            {
        //                                String StrDeleteErrorResult;
        //                                DataTable DeleteDtData = new DataTable();
        //                                DeleteDtData = BL.SelectGaugeMaster(Convert.ToString(GrdGauge[Selectedrow, 1]), "Delete", "");
        //                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
        //                                if (StrDeleteErrorResult == "547")
        //                                {
        //                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
        //                                }
        //                                else if (StrDeleteErrorResult == "No Error")
        //                                {
        //                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                                    TxtSGaugecode.Clear();
        //                                    FillGrid();
        //                                }
        //                                else
        //                                {
        //                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
        //                                }
        //                            }
        //                        }
        //                    }
        //                }
        //           // }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void GrdFixture_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFixture.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                    FrmV.Show(this);
                }
                if (GrdFixture.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                        FrmV.Show(this);
                    }
                    if (GrdFixture.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtGaugecode_TextChanged(object sender, EventArgs e)
        {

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
        private void CalculateTotalPages(int PageSize)
        {
          
        }

      
        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
             
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
             
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
             
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
 
        }

        private void GrdGauge_Click(object sender, EventArgs e)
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

                                 //SW.SetFunctionalrights("Quality", "Gauge");
                                 SW.SWFormButtonStatus(this, StrAction);
                                 TxtGaugecode.Text = Convert.ToString(GrdGauge[Selectedrow, 1]);
                                 TxtGaugename.Text = Convert.ToString(GrdGauge[Selectedrow, 2]);
                                 DisplayHeaderTable(TxtGaugecode.Text, "SelectGaugeHD");
                                 DisplayDtTable(TxtGaugecode.Text);
                                 TxtGaugecode.ReadOnly = true;
                                 TbGauge.SelectedTab = Add;
                                 SW.SWFormButtonStatus(this, "Update");
                                 TxtGaugecode.ReadOnly = true;
                                 TxtGaugename.Focus();
                             }
                             else if (GrdGauge.ColSel == 17)
                             {
                                 StrAction = "Delete";


                                 //SW.SetFunctionalrights("Quality", "Gauge");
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
                                     DeleteDtData = BL.SelectGaugeMaster(Convert.ToString(GrdGauge[Selectedrow, 1]), "Delete", "");
                                     StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                     if (StrDeleteErrorResult == "547")
                                     {
                                         MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                     }
                                     else if (StrDeleteErrorResult == "No Error")
                                     {
                                         MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                         TxtSGaugecode.Clear();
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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            try
            {

                DataTable DS = new DataTable();

                DS = BL.SelectGaugeMaster(TxtSGaugecode.Text, "Get", TxtSitemCode.Text);

                int row = DS.Rows.Count;
                if (row > 0)
                {
                    GrdGauge.DataSource = DS;
                    SW.SWRowHeaderNocomp(GrdGauge);
                }
                else
                {
                    GrdGauge.DataSource = DS;
                    GrdGauge.Refresh();
                }
                SW.SWRowHeaderNocomp(GrdGauge);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSitemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSitemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

        private void TxtSitemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GaugeMas");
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

      
    }
}

       
    

