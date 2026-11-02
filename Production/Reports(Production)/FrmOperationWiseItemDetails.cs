using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmOperationWiseItemDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();
        SqlConnection con;
        public FrmOperationWiseItemDetails()
        {
            InitializeComponent();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                Flxpopup.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            Flxpopup.DataSource = null;
            Flxpopup.Rows = 1;
        }

        private void FrmOperationWiseItemDetails_Load(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Operation":
                    //SW.SWComSearch("select distinct MainGroupCode,MainGroupName from tbl_maingroup Where MainGroupCode in (Select MainGroup from Tbl_BomHd)", "MainGroup", "MainGroupCode", "MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct OperationCode,OperationName from Tbl_Operation", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Item":
                    //SW.SWComSearch("select distinct MainGroupCode,MainGroupName from tbl_maingroup Where MainGroupCode in (Select MainGroup from Tbl_BomHd)", "MainGroup", "MainGroupCode", "MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct  a.ItemCode ,RetItemName   from Tbl_ItemStock a   inner join Tbl_flowprocessdt b on a.itemcode=b.RetItemCode  inner join Tbl_operation c on b.OpCode=c.OperationCode where OpCode='" + TxtopCode.Text + "'", "Item", "a.ItemCode", "RetItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {


                case "Operation":
                    TxtopCode.Text = FrmView.listvar;
                    TxtOpName.Text = FrmView.ListSubVar;
                    break;
                case "Item":
                      TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectFGCOVERAGE("", TxtopCode.Text, TxtItemCode.Text, "ReportData","");
            Flxpopup.DataSource = null;
            if (Dt.Rows.Count > 0)
            {
                Flxpopup.DataSource = Dt;
                Flxpopup.AutoSizeCols();
            }
            SW.SWRowHeaderNocomp(Flxpopup);
        }

        private void TxtOpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Operation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_Enter(object sender, EventArgs e)
        {
            lbl3.Visible = true;
        }

        private void TxtOpName_Leave(object sender, EventArgs e)
        {
            lbl3.Visible = false;
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtopCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Operation Should not be empty",SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    TxtopCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        if (TxtopCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Operation Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtopCode.Focus();
                        }
                        //CodeGen();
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtopCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "operationwisedetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Operation Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        TxtopCode.Focus();
                    }
                    //CodeGen();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }
    }
}
