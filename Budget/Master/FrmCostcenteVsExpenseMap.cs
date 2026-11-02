using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmCostcenteVsExpenseMap : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult,ShowRecord="";
        SqlConnection con;
        private int MainCategory = 2;
        DataTable dt = new DataTable();
        public FrmCostcenteVsExpenseMap()
        {
            InitializeComponent();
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
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }

            }
        }
        public void ChangeRecord(String StrAction)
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
        private void GridLoad()
        {
            con = SW.SwotConnection();
            con.Open();
            GrdCostCenterVsExpenseMap.Rows.Count = 1;
            ShowRecord = "Cancel";
            DataTable dt = new DataTable();
            string qry = ";with Notin as (select distinct GName from Tbl_MainGroupHeader where MainGroupName='INDIRECT EXPENSES' or MainGroupName= 'DIRECT EXPENSES' except select Grouphead from Tbl_CostCenterVsExp)select distinct a.GName from Tbl_MainGroupHeader a join Notin b on a.GName=b.GName and MainGroupName='INDIRECT EXPENSES' or MainGroupName= 'DIRECT EXPENSES'";
            SqlCommand cmd = new SqlCommand(qry, con);
            SqlDataReader dr = cmd.ExecuteReader();
            int row = 0;
            while (dr.Read())
            {
                GrdCostCenterVsExpenseMap.Rows.Add();
                GrdCostCenterVsExpenseMap[row + 1, "Grouphead"] = dr["GName"].ToString();
                //string ss;
                //ss = Convert.ToString(GrdCostCenterVsExpenseMap[row + 1, 3]);
                row++;
            }
            SW.SWRowHeaderNocomp(GrdCostCenterVsExpenseMap);
        }
        private void GridLoad1()
        {
            int selectedRow = GrdCostCenterVsExpenseMap.Row;
            String Para = "", NotIn = "";
            DataTable Dt = new DataTable();
            if (BtnSubmit.Text == "&Submit")
            {
                Dt = BL.SelectCostCenterVsexp("Select", "", "");
            }
            else
            {
                Dt = BL.SelectCostCenterVsexp("Select1", "", "");
            }
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i < Dt.Rows.Count)
                    {
                        if (Para == "")
                        {
                            Para = Dt.Rows[i]["CostCategoryName"].ToString();
                        }
                        else
                        {
                            Para = Para + "|" + Dt.Rows[i]["CostCategoryName"].ToString();
                        }

                        i++;
                    }
                    if (GrdCostCenterVsExpenseMap.ColSel == 2)
                    {
                        Column comboCol = GrdCostCenterVsExpenseMap.Cols[2];
                        comboCol.ComboList = Para;
                        SW.SWRowHeaderNocomp(GrdCostCenterVsExpenseMap);

                    }
                }
       
        }
        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Grouphead", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainCategory", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(String)));
            for (int i = 1; i < GrdCostCenterVsExpenseMap.Rows.Count; i++)
            {
                string s = Convert.ToString(GrdCostCenterVsExpenseMap[i, 2]);
                if (s != "")
                {
                    DRow = DtData.NewRow();
                    DRow["Grouphead"] = Convert.ToString(GrdCostCenterVsExpenseMap[i, 1]);
                    DRow["MainCategory"] = Convert.ToString(GrdCostCenterVsExpenseMap[i, 2]);
                    DRow["SlNo"] = Convert.ToInt32(i);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDatetime"] = SW.SWDateNow().ToString();
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            String sChkAssignedFlag;
            if (ChkAssigned.Checked == true)
            {
                sChkAssignedFlag = "1";
            }
            else
            {
                sChkAssignedFlag = "0";
            }
            String sChkUnAssignedFlag;
            if (ChkUnAssigned.Checked == true)
            {
                sChkUnAssignedFlag = "1";
            }
            else
            {
                sChkUnAssignedFlag = "0";
            }

            dt.Rows.Clear();
            dt = BL.SelectCostCenterVsExpense(sChkAssignedFlag, sChkUnAssignedFlag, MdlAuto.StrUserName, SW.SWDateNow(), Type, DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Budget", "Cost Center Vs Expense");
                StrAction = "Save";  
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";   
                GrdCostCenterVsExpenseMap.Rows.Count = 1;
                GridLoad1();
                GridLoad();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FrmCostcenteVsExpenseMap_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void FrmCostcenteVsExpenseMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Budget", "Cost Center Vs Expense");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmCostcenteVsExpenseMap_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            ChkUnAssigned.Checked = true;
            SW.SWRowHeaderNocomp(GrdCostCenterVsExpenseMap);
            SW.SetFunctionalrights("Budget", "Cost Center Vs Expense");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridLoad();
          
        }

        private void GrdCostCenterVsExpenseMap_Click(object sender, EventArgs e)
        {
            GridLoad1();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Budget", "Cost Center Vs Expense");
                    StrAction = "Save";  
                    SW.SWFormButtonStatus(this, "Save");
                    BtnSubmit.Text = "&Submit";
                    GridLoad();
                    GridLoad1();
                    ChkUnAssigned.Checked = true;
                    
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
        private void Clear()
        {
            if (ChkUnAssigned.Checked)
            {
                ChkUnAssigned.Checked = false;
            }
            else
            {
                ChkAssigned.Checked = false;
            }
        }

        private void ChkAssigned_CheckedChanged(object sender, EventArgs e)
        {
            if (StrAction != "Update")
            {
                FrmCostcenteVsExpenseMap_Activated("", e);
                SW.SetFunctionalrights("Budget", "Cost Center Vs Expense");
                BtnSubmit.Text = "&Update";
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Update");
            }
            con = SW.SwotConnection();
            con.Open();
            GrdCostCenterVsExpenseMap.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectCostCenterVsexp("SelectProcess", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdCostCenterVsExpenseMap.Rows.Add();
                    GrdCostCenterVsExpenseMap[i + 1, 1] = dt.Rows[i]["Grouphead"].ToString();
                    GrdCostCenterVsExpenseMap[i + 1, 2] = dt.Rows[i]["MainCategory"].ToString();

                }
                SW.SWRowHeaderNocomp(GrdCostCenterVsExpenseMap);
            }
         
        }
        private void ChkUnAssigned_CheckedChanged(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
            GridLoad();
            GridLoad1();
        }

        //private void GrdCostCenterVsExpenseMap_CellChanged(object sender, RowColEventArgs e)
        //{
        //    int serow=GrdCostCenterVsExpenseMap.Row;
        //    int secol=GrdCostCenterVsExpenseMap.Col;
        //    if (e.Col == 2)
        //    {
        //        List<String> lstTmp = new List<string>();
        //        if (BtnSubmit.Text != "&Submit")
        //        {
        //            for (int i = 1; i < GrdCostCenterVsExpenseMap.Rows.Count; i++)
        //            {
        //                lstTmp.Add(GrdCostCenterVsExpenseMap.GetData(i, 1).ToString() + ":" + GrdCostCenterVsExpenseMap.GetData(i, 2).ToString());
        //            }
        //            String[] duplicateKeys = lstTmp.GroupBy(x => x)
        //                    .Where(group => group.Count() > 1)
        //                     .Select(group => group.Key).ToArray();
        //            if (duplicateKeys.Length > 0)
        //            {
        //                MessageBox.Show(" MainCategory Already Exists", SW.strCompanyName);
        //                GrdCostCenterVsExpenseMap[serow, secol] = "";
        //            }
        //        }
        //    }
        //}
     
        
        
    }
}
