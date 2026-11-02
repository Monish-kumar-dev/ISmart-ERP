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
    public partial class FrmOperationOrderMaster : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int _intIncNo;
        String TmpInc;

        public FrmOperationOrderMaster()
        {
            InitializeComponent();
        }

        private void GrdOprOrder_DoubleClick(object sender, EventArgs e)
        {
            if (GrdOprOrder.ColSel == 1)
            {
                Callsearch("OperationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationOrderMaster");
                FrmV.ShowDialog(this);
            }
        }



        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "OperationCode":
                    SW.SWComSearch("select distinct OperationCode,OperationName from Tbl_Operation", "OperationCode", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "OperationCode":
                    int RowCount1 = GrdOprOrder.Rows.Count;
                    if ((GrdOprOrder.Row + 1) == RowCount1)
                    {
                        if (SW.SWFlexGridCheckReapted(GrdOprOrder, FrmView.listvar, 1))
                        {
                            RowCount1 = GrdOprOrder.Rows.Count;
                            GrdOprOrder[RowCount1 - 1, 1] = FrmView.listvar;
                            GrdOprOrder[RowCount1 - 1, 2] = FrmView.ListSubVar;
                            SW.C1RowInsert(GrdOprOrder);
                            SW.SWRowHeaderNocomp(GrdOprOrder);
                        }
                        else
                        {
                            MessageBox.Show("This MachineCode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdOprOrder);
                    }
                    else
                    {
                        int selectRow1 = GrdOprOrder.Row;
                        if (SW.SWFlexGridCheckReapted(GrdOprOrder, FrmView.listvar, 1))
                        {
                            GrdOprOrder[selectRow1, 1] = FrmView.listvar;
                            GrdOprOrder[selectRow1, 2] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This MachineCode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdOprOrder);
                    }
                    break;
                
            }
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
                if (SW.SWFlxGridValidate(GrdOprOrder))
                {
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertOperation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertOperation(StrFlagtype);
            }
        }

        private void InsertOperation(String Type)
        {
            
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
            for (int i = 0; i < GrdOprOrder.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["OperationCode"] = Convert.ToString(GrdOprOrder[i + 1, 1]);
                DRow["OperationName"] = Convert.ToString(GrdOprOrder[i + 1, 2]);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

         
            dt = BL.InsertOperatonOrder(SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdOprOrder.Rows.Count = 1;
                GrdOprOrder.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Operation Order");
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            if (MdlAuto.ModuleName == "Production")
            {
                SW.SetFunctionalrights("Production", "Operation Order");
            }

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdOprOrder.Rows.Count = 1;
                GrdOprOrder.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
            }
        }

        private void GrdOprOrder_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdOprOrder.ColSel == 1)
                {
                    Callsearch("OperationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationOrderMaster");
                    FrmV.ShowDialog(this);
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdOprOrder.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdOprOrder);
                    SW.SWRowHeaderNocomp(GrdOprOrder);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdOprOrder);
                SW.SWRowHeaderNocomp(GrdOprOrder);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdOprOrder, GrdOprOrder.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(GrdOprOrder);
        }

        private void GrdOprOrder_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdOprOrder.ColSel == 1)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OperationOrderMaster");
                FrmV.ShowDialog(this);
            }
        }

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrl.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdOprOrder.Rows.Count = 1;
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }

                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdOprOrder.Rows.Count = 1;
                        GrdOprOrder.Rows.Count = 2;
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

        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOperatonOrder("", "Fill");

            int row = dt.Rows.Count;
            GrdOprOrder.Rows.Count = 1;
            for (int i = 0; i < row; i++)
            {
                GrdOprOrder.Rows.Add();
                GrdOprOrder[i + 1, 1] = dt.Rows[i]["OperationCode"].ToString();
                GrdOprOrder[i + 1, 2] = dt.Rows[i]["OperationName"].ToString();
                SW.SWRowHeaderNocomp(GrdOprOrder);
            }
        }

        private void GrdOpEdit_Click(object sender, EventArgs e)
        {
           
        }

        public void DisplayDtTable(String OperationCode)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectOperatonOrder(OperationCode, "DisplayDt");

                int row = dt.Rows.Count;
                GrdOprOrder.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {
                    GrdOprOrder.Rows.Add();
                    GrdOprOrder[i + 1, 1] = dt.Rows[i]["OperationCode"].ToString();
                    GrdOprOrder[i + 1, 2] = dt.Rows[i]["OperationName"].ToString();
                    SW.SWRowHeaderNocomp(GrdOprOrder);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpEdit_MouseClick(object sender, MouseEventArgs e)
        {
            
        }
      
        private void FrmOperationOrderMaster_Load(object sender, EventArgs e)
        {
            if (MdlAuto.ModuleName == "Production")
            {
                SW.SetFunctionalrights("Production", "Operation Order");
            }
                
            FillGrid();
        }


    }
}
