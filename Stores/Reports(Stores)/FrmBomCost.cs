using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmBomCost : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();

        DataTable DtAllocatetmp = new DataTable();
        System.Data.DataTable DtDataSelect = new System.Data.DataTable();
        public FrmBomCost()
        {
            InitializeComponent();
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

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
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                SqlDataReader TheReader;
                SqlConnection con;
                SqlCommand cmd;
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        private void FrmBomCost_Load(object sender, EventArgs e)
        {
            CmbPrint.SelectedIndex = 0;
          
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);

            filter();
        }
        private void filter()
        {
            TxtSItemCode.ForeColor = Color.Gray;
            TxtSItemCode.Text = "Press F1 For Choose";
            this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
            this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            TxtSLocationCode.ForeColor = Color.Gray;
            TxtSLocationCode.Text = "Press F1 For Choose";
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Item":

                    // SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.Locationcode,b.LocationName from Tbl_ItemHd a,Tbl_location b where b.Locationcode ='" + TxtSLocationCode.Text + "' and a.EntryDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Item", "a.ItemCode", "ItemName", this, "WHERE", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd", "Item", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                     
                    break;
                case "Location":

                    SW.SWComSearch("select distinct Locationcode,LocationName from Tbl_location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;
            }
        }

       
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    TxtSItemCode.Text = FrmView.listvar;
                   // TxtSItemName.Text = FrmView.ListSubVar;
                    TxtSItemCode.ForeColor = Color.Black;
                    break;

                case "Location":
                    TxtSLocationCode.Text = FrmView.listvar;
                   // TxtSLocationName.Text = FrmView.ListSubVar;
                    TxtSLocationCode.ForeColor = Color.Black;
                    break;




            }
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text != "Press F1 For Choose")
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Location Code Should Not be Empty");
                return;
            }
        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
            FrmV.ShowDialog(this);

        }

        private void TxtSItemCode_Enter(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
                TxtSItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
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

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text.Length == 0)
            {
                TxtSItemCode.Text = "Press F1 For Choose";
                TxtSItemCode.ForeColor = Color.Gray;

            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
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

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomCost");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text.Length == 0)
            {
                TxtSLocationCode.Text = "Press F1 For Choose";
                TxtSLocationCode.ForeColor = Color.Gray;

            }
        }

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text == "Press F1 For Choose")
            {
                TxtSLocationCode.Text = "";
                TxtSLocationCode.ForeColor = Color.Gray;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
                        else
                        {

                            //FillGrid();
                        }
                    }
                }
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        //else
                        //{

                        //    FillGrid();
                        //}
                    }
                }
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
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
        private void Emt()
        {
            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
            }
            if (TxtSLocationCode.Text == "Press F1 For Choose")
            {
                TxtSLocationCode.Text = "";
            }
        }
        
        private void btnRefresh_Click(object sender, EventArgs e)
        {
            FlxGrdBomCost.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, FlxGrdBomCost.Rows.Count, FlxGrdBomCost.Cols.Count);
            DtDataSelect.Rows.Clear();
            CmbPrint.SelectedIndex = 0;
            TxtSItemCode.Clear();         
            TxtSLocationCode.Clear();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            FlxGrdBomCost.Rows.Count = 1;
            filter();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdBomCost.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxGrdBomCost.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdBomCost.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
            
            if (SW.ValidateForm(this))
            {
               // FlxGrdBomCost.Cols.Count = 5;
               // FlxGrdBomCost.Rows.Count = ;
                DtDataSelect = BL.SelectBomCost(TxtSLocationCode.Text ,TxtFrom.Text, TxtTo.Text, TxtSItemCode.Text);
                FlxGrdBomCost.DataSource = DtDataSelect;
                FlxGrdBomCost.AutoSizeCols();
              //  filter();
            }
            SW.SWRowHeaderNoComp(FlxGrdBomCost);
        }


    }
}
