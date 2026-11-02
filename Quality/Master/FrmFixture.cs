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

namespace SWOT_MFG
{
    public partial class FrmFixture : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, ss, IncNo;
        DataTable dt1 = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmFixture()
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

        private void FrmFixture_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWGridColor(GrdOperation);
                SW.SWGridColor(GrdFixture);
                //SW.SWRowHeaderNo(GrdOperation);
                SW.SWRowHeaderNo(GrdFixture);
                SW.SWFormColor(this);
                GrdFixture.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SetFunctionalrights("Quality", "Jig/Fixture");
                SW.SWFormButtonStatus(this, "");
               
                //FillGrid();
                AutoComplete();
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
            //GrdOperation.Rows.Clear();          
            DataTable dt = new DataTable();
            //dt.Tables.Clear();
            dt = BL.SelectJigFix("Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = dt.Rows.Count;
            if (dt.Rows.Count > 0)
            {
                //GrdOperation.Rows.Clear();
                //for (int i = 0; i <= dt.Rows.Count - 1; i++)
                //{
                //    GrdOperation.Rows.Add();
                //    GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["FixCode"].ToString();
                //    GrdOperation.Rows[i].Cells[1].Value = dt.Rows[i]["FixName"].ToString();
                //}
                GrdOperation.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = dt;
                GrdOperation.Refresh();
            }
        }

        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();          
            DataTable dt = new DataTable();
            //dt.Tables.Clear();
            dt = BL.SelectJigFix("Fill1", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int row = dt.Rows.Count;
            if (dt.Rows.Count > 0)
            {
                //GrdOperation.Rows.Clear();
                //for (int i = 0; i <= dt.Rows.Count - 1; i++)
                //{
                //    GrdOperation.Rows.Add();
                //    GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["FixCode"].ToString();
                //    GrdOperation.Rows[i].Cells[1].Value = dt.Rows[i]["FixName"].ToString();
                //}
                GrdOperation.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = dt;
                GrdOperation.Refresh();
            }
        }

        private void FrmFixture_KeyPress(object sender, KeyPressEventArgs e)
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
                String FlagType = "";

                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtFix.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("FixCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdFixture.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["FixCode"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(GrdFixture.Rows[i].Cells[0].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //if (StrAction == "Save")
            //{
            DtInsert = BL.JigFix(TxtFix.Text,
                TxtJigFixName.Text, "", CmbType.Text, TxtRate.Text,
                TxtPurDate.Text, TxtLife.Text, CmbLifeType.Text, TxtMake.Text,
                SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType,
                DtAllocate);
            //}
            //else
            //{
            //    DtInsert = BL.JigFix(TxtJigFixCode.Text,
            //    TxtJigFixName.Text, IncNo.ToString(), CmbType.Text, TxtRate.Text,
            //    TxtPurDate.Text, TxtLife.Text, CmbLifeType.Text, TxtMake.Text,
            //    SWOT_MFG.MdlAuto.StrUserName,
            //    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType,
            //    DtAllocate);
            //}
            ErrorResult = BL.checkErrorinDatatable(DtInsert);           
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "Jig/Fixture");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                //TxtJigFixCode.ReadOnly = true;
                CmbType.Enabled = true;
                GrdFixture.Rows.Clear();
                //TxtPurDate.Clear();
                SW.SWCntrlsClear(this);              
                FillGrid();
                AutoComplete();
                DTP1.Value = DateTime.Now;
                //TxtJigFixCode.Focus();          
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
                    case "Jig":
                        SW.SWComSearch("select distinct FixCode,FixName from Tbl_JigHd", "Jig", "FixCode", "FixName", this, "", "Jig/Fix Code", "Jig/Fix Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Part":
                        SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Jig":
                        TxtSJigCode.Text = FrmView.listvar;
                        break;

                    case "Part":
                        int RowCount = GrdFixture.RowCount;
                        if ((GrdFixture.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdFixture, FrmView.listvar, 0))
                            {
                                RowCount = GrdFixture.RowCount;
                                GrdFixture.Rows.Add();
                                GrdFixture.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdFixture.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdFixture.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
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
                                GrdFixture.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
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

        public void DisplayHeaderTable(String FixCode)
        {
            try
            {              
                DataTable dt = new DataTable();
                dt = BL.SelectJigFix("SelectHd", FixCode, CurrentPageIndex.ToString(), CmbPageSize.Text);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        TxtFix.Text = dt.Rows[i]["FixCode"].ToString();
                        TxtJigFixName.Text = dt.Rows[i]["FixName"].ToString();
                        CmbType.Text = dt.Rows[i]["Type"].ToString();
                        TxtRate.Text = dt.Rows[i]["Rate"].ToString();
                        if (dt.Rows[i]["DatePur"].ToString() == "" || dt.Rows[i]["DatePur"] == DBNull.Value)
                        {
                            TxtPurDate.Text = "";
                        }
                        else
                        {
                            TxtPurDate.Text = (Convert.ToDateTime(dt.Rows[i]["DatePur"]).ToString("dd/MM/yyyy"));
                        }
                        TxtLife.Text = dt.Rows[i]["Life"].ToString();
                        CmbLifeType.Text = dt.Rows[i]["LifeType"].ToString();
                        TxtMake.Text = dt.Rows[i]["Make"].ToString();
                        IncNo = dt.Rows[i]["IncNo"].ToString();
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
                dt = BL.SelectJigFix("SelectDt", FixCode, CurrentPageIndex.ToString(), CmbPageSize.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdFixture.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdFixture.Rows.Add();
                        GrdFixture.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdFixture.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdFixture.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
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

        private void FrmFixture_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Quality", "Jig/Fixture");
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
                    //if (SW.ChkRepeatData("Tbl_JigHd", "FixCode", TxtJigFixCode.Text))
                       // if (SW.ChkRepeatData("Tbl_JigHd", "FixCode", TxtFix.Text) == false)
                        //{
                        //    TxtFix.Clear();
                        //    return;

                        //}
                        //else
                        //{
                            StrAction = "Save";
                        //}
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
                            AutoComplete();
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
                    SW.SetFunctionalrights("Quality", "Jig/Fixture");
                    SW.SWFormButtonStatus(this, StrAction);                    
                    CmbType.Enabled = true;
                    GrdFixture.Rows.Clear();
                    //TxtPurDate.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    //TxtJigFixCode.Focus();
                    AutoComplete();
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
                TxtSJigCode.Clear();
                FillGrid1();
                TxtSJigCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (StrAction != "Update")
            //{
            //    SqlConnection con;                
            //    SqlDataReader dr;
            //    String cm;
            //    int count;
            //    con = SW.SwotConnection();
            //    con.Open();
            //    cm = "select COUNT(*) as Inc  from Tbl_JigHd where FixCode in(select MAX(fixcode) from Tbl_JigHd where FixCode like '" + CmbType.SelectedItem.ToString() + "%')";
            //    SqlCommand cmd = new SqlCommand(cm, con);
            //    dr = cmd.ExecuteReader();
            //    while (dr.Read())
            //    {
            //        if (dr["Inc"].ToString() == "0")
            //        {
            //            count = 1;
            //            if (CmbType.SelectedItem.ToString() == "Jig")
            //            {
            //                ss = Convert.ToString(string.Format("{0:D5}", count));
            //                TxtJigFixCode.Text = "JIG" + ss;
            //            }
            //            if (CmbType.SelectedItem.ToString() == "Fix")
            //            {
            //                ss = Convert.ToString(string.Format("{0:D5}", count));
            //                TxtJigFixCode.Text = "FIX" + ss;
            //            }
            //        }
            //        else
            //        {
            //            cm = "select SUBSTRING(FixCode,4,7)  from Tbl_JigHd where FixCode in(select MAX(fixcode) from Tbl_JigHd where FixCode like '" + CmbType.SelectedItem.ToString() + "%')";
            //            cmd = new SqlCommand(cm, con);
            //            dr.Close();
            //            dr = cmd.ExecuteReader();
            //            while (dr.Read())
            //            {
            //                ss = dr[0].ToString();
            //                if (CmbType.SelectedItem.ToString() == "Jig")
            //                {
            //                    count = Convert.ToInt32(dr[0].ToString());
            //                    count += 1;
            //                    ss = Convert.ToString(string.Format("{0:D5}", count));
            //                    TxtJigFixCode.Text = "JIG" + ss;
            //                }
            //                else if (CmbType.SelectedItem.ToString() == "Fix")
            //                {
            //                    count = Convert.ToInt32(dr[0].ToString());
            //                    count += 1;
            //                    ss = Convert.ToString(string.Format("{0:D5}", count));
            //                    TxtJigFixCode.Text = "FIX" + ss;
            //                }
            //            }
            //        }
            //    }
            //    dr.Close();
            //    cmd.Dispose();
            //    con.Close();
            //}
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction != "Update")
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbLifeType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRate.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLife_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtLife.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtPurDate);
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

        private void TxtPurDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtPurDate.Text.Length < 10)
                {
                    SW.IsDate(TxtPurDate.Text);
                    TxtPurDate.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPurDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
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
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JigFix");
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

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction != "Update")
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbLifeType_KeyDown(object sender, KeyEventArgs e)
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

        private void GrdFixture_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFixture.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JigFix");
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

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
          
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJigCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Jig");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JigFix");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJigCode_Enter(object sender, EventArgs e)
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

        private void TxtSJigCode_Leave(object sender, EventArgs e)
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

        private void TxtSJigCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Jig");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JigFix");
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

        private void TxtSJigCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Jig");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JigFix");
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

        private void TxtSJigCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSJigCode.Text != "")
                {
                    //GrdOperation.Rows.Count = 1;
                    //GrdOperation.Rows.Clear();                  
                    DataTable dt = new DataTable();
                    dt = BL.SelectJigFix("TextChanged", TxtSJigCode.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
                    int row = dt.Rows.Count;
                    if (dt.Rows.Count > 0)
                    {
                        GrdOperation.DataSource = dt;
                        SW.SWRowHeaderNocomp(GrdOperation);
                        //SW.SWRowHeaderNocomp(GrdOperation);
                        //for (int i = 0; i <= dt.Rows.Count - 1; i++)
                        //{
                        //    GrdOperation.Rows.Add();
                        //    GrdOperation[i + 1, 1] = dt.Rows[i]["FixCode"].ToString();
                        //    GrdOperation[i + 1, 2] = dt.Rows[i]["FixName"].ToString();
                        //}
                    }
                    else
                    {
                        GrdOperation.DataSource = dt;
                        GrdOperation.Refresh();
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

        private void TxtJigFixCode_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtJigFixCode.Text != "")
            //    {
            //        if (StrAction == "Save")
            //        {
            //            if (SW.ChkRepeatData("Tbl_JigHd", "FixCode", TxtJigFixCode.Text) == false)
            //            {
            //                TxtJigFixCode.Text = "";
            //                TxtJigFixCode.Focus();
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

        private void TbFixture_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbFixture.SelectedTab.Text == "Edit")
                {
                    GrdFixture.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Jig/Fixture");
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnFirst.Visible = true;
                    BtnLast.Visible = true;
                    BtnPrevious.Visible = true;
                    BtnNext.Visible = true;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdFixture.Rows.Clear();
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
        public void AutoComplete()
        {
            dt1 = BL.SelectJigFix("AutoCompleteJIGCode", Convert.ToString(TxtFix.Text),"","");
            SW.SWSetAutoCompleteTextBox(TxtFix, dt1);

            
        }

        private void TxtJigFixCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectJigFix("AutoCompleteJIGCode", Convert.ToString(TxtFix.Text),"","");
            if (dt1.Rows.Count > 0)
            {
                SW.SWSetAutoCompleteTextBox(TxtFix, dt1);
            }
        }

        private void TxtFix_Leave(object sender, EventArgs e)
        {
            //SW.TextValidate(TxtPartyName, 3, 200, "PartyName");
            
            if (StrAction == "Save")
            {
                if (TxtFix.Text != "")
                {
                  //  SW.ChkRepeatData("Tbl_JigHd", "FixCode", TxtFix.Text)
                    if (SW.ChkRepeatData("Tbl_JigHd", "FixCode", TxtFix.Text))
                    {

                    }
                    else
                    {
                        TxtFix.Clear();
                        TxtFix.Focus();
                    }

                }
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            //dt = BL.SelectTenSch("FillGrid", "", MdlAuto.StrAccYear, "", "", "", "", "", "");
            dt = BL.SelectJigFix("Fill1", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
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
            if (GrdOperation.Rows.Count > 1)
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
            if (Convert.ToDouble(GrdOperation.Rows.Count) > 2)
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
            TxtPageNo_Validated("", e);
            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void GrdOperation_Click(object sender, EventArgs e)
        {
            try
            {
                if (GrdOperation.MouseRow > 0)
                {
                    int Selectedrow = GrdOperation.Row;
                    if (Selectedrow >= 1)
                    {
                        if (Convert.ToString(GrdOperation[Selectedrow, 2]) != "")
                        {
                            if (GrdOperation.ColSel == 14)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                //SW.SetFunctionalrights("Quality", "Instrument");
                                SW.SWFormButtonStatus(this, StrAction);
                                TxtFix.Text = Convert.ToString(GrdOperation[Selectedrow, 2]);
                                TxtJigFixName.Text = Convert.ToString(GrdOperation[Selectedrow, 3]);
                                DisplayHeaderTable(TxtFix.Text);
                                DisplayDtTable(TxtFix.Text);
                                TbFixture.SelectedTab = Add;
                                //TxtItemcode.ReadOnly = true;
                                SW.SWFormButtonStatus(this, "Update");
                                //FillGrid();
                                //TxtItemName.Focus();
                            }
                            else if (GrdOperation.ColSel == 15)
                            {
                                StrAction = "Delete";
                                //SW.SetFunctionalrights("Quality", "Instrument");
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
                                    DeleteDtData = BL.SelectJigFix("Delete",Convert.ToString(GrdOperation[Selectedrow, 2]), "", "");

                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSJigCode.Clear();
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

       








    }
}
           
        
        
           
        

    
