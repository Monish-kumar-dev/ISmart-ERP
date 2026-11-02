using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;



namespace SWOT_MFG
{

       
    public partial class FrmBOMTemplate : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String  StrErrorResult;
        String Itemcode;
        double GST1 = 0;
        int PndFlag = 1;
        int _intIncNo, _RevIncNo;
        String TmprevInc;
        int incno;
        private static string CostEstimationNo, RefWoNo = "";
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        public FrmBOMTemplate()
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
     

        public void Codegen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt = new DataTable();
                dt = BL.BOMTempSelect("", "MaxIncNo");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
                    {
                        incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                       // TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtTempNo.Text = "0001";
                    }
                    else
                    {
                         incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                       // TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtTempNo.Text = Convert.ToString(String.Format("{0:D4}", incno + 1));
                    }
                }
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "TemplateNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "TemplateNo", "TemplateNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Item", "Item", "", "", "", "", "", "", "", "", "");
                    break;
                case "Material":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Material", "Material", "", "", "", "", "", "", "", "", "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "TemplateNo":
                    TxtSWoNo.Text = FrmViewNew.listvar;
                    break;
                case "Material":
                    int CurrentRow = FlxToolBOM.Rows.Count;
                    if ((FlxToolBOM.Row + 1) == CurrentRow)
                    {

                        CurrentRow = FlxToolBOM.Rows.Count;
                        String Itemcode = FrmViewNew.listvar;
                        FlxToolBOM[CurrentRow - 1, 5] = FrmViewNew.listvar;
                        FlxToolBOM[CurrentRow - 1, 6] = FrmViewNew.ListSubVar;
                        DataTable Dt = new DataTable();
                        Dt = BL.BOMTempSelect(FrmViewNew.listvar, "ItemDet");
                        if (Dt.Rows.Count > 0)
                        {
                            FlxToolBOM[CurrentRow - 1, 7] = Dt.Rows[0]["ItemShape"].ToString();
                            FlxToolBOM[CurrentRow - 1, 8] = Dt.Rows[0]["StandardName"].ToString();
                            FlxToolBOM[CurrentRow - 1, 9] = Dt.Rows[0]["GradeName"].ToString();
                            FlxToolBOM[CurrentRow - 1, 12] = Dt.Rows[0]["Length"].ToString();
                            FlxToolBOM[CurrentRow - 1, 13] = Dt.Rows[0]["Width"].ToString();
                            FlxToolBOM[CurrentRow - 1, 14] = Dt.Rows[0]["Thicness"].ToString();
                        }
                        FlxToolBOM.Cols[10].Selected = true;
                        FlxToolBOM.Cols[10].AllowEditing = true;
                    }
                    else
                    {

                        CurrentRow = FlxToolBOM.Rows.Count;
                        String Itemcode = FrmViewNew.listvar;
                        FlxToolBOM[CurrentRow, 5] = FrmViewNew.listvar;
                        FlxToolBOM[CurrentRow, 6] = FrmViewNew.ListSubVar;
                        DataTable Dt = new DataTable();
                        Dt = BL.BOMTempSelect(FrmViewNew.listvar, "ItemDet");
                        if (Dt.Rows.Count > 0)
                        {
                            FlxToolBOM[CurrentRow, 7] = Dt.Rows[0]["ItemShape"].ToString();
                            FlxToolBOM[CurrentRow, 8] = Dt.Rows[0]["StandardName"].ToString();
                            FlxToolBOM[CurrentRow, 9] = Dt.Rows[0]["GradeName"].ToString();
                            FlxToolBOM[CurrentRow, 12] = Dt.Rows[0]["Length"].ToString();
                            FlxToolBOM[CurrentRow, 13] = Dt.Rows[0]["Width"].ToString();
                            FlxToolBOM[CurrentRow, 14] = Dt.Rows[0]["Thicness"].ToString();
                        }
                        FlxToolBOM.Cols[10].Selected = true;
                        FlxToolBOM.Cols[10].AllowEditing = true;


                    }
                    break;
                case "Item":
                    int RowCount = FlxToolBOM.Rows.Count;
                    if ((FlxToolBOM.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(FlxToolBOM, FrmViewNew.listvar, 1))
                        {
                            RowCount = FlxToolBOM.Rows.Count;
                            FlxToolBOM[RowCount - 1, 2] = FrmViewNew.listvar;
                            FlxToolBOM[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            FlxToolBOM[RowCount - 1, 4] = FrmViewNew.ListSubVar1;

                            if (Convert.ToString(FlxToolBOM[RowCount - 1, 1]) != "Manfacturing")
                            {
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMTempSelect(FrmViewNew.listvar, "ItemDet");
                                if (Dt.Rows.Count > 0)
                                {
                                    FlxToolBOM[RowCount - 1, 7] = Dt.Rows[0]["ItemShape"].ToString();
                                    FlxToolBOM[RowCount - 1, 8] = Dt.Rows[0]["StandardName"].ToString();
                                    FlxToolBOM[RowCount - 1, 9] = Dt.Rows[0]["GradeName"].ToString();
                                    FlxToolBOM[RowCount - 1, 12] = Dt.Rows[0]["Length"].ToString();
                                    FlxToolBOM[RowCount - 1, 13] = Dt.Rows[0]["Width"].ToString();
                                    FlxToolBOM[RowCount - 1, 14] = Dt.Rows[0]["Thicness"].ToString();
                                }
                            }
                            FlxToolBOM.Cols[10].Selected = true;
                            FlxToolBOM.Cols[10].AllowEditing = true;
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWFlexGridCheckReapted(FlxToolBOM, FrmViewNew.listvar, 1))
                        {
                            RowCount = FlxToolBOM.Rows.Count;
                            FlxToolBOM[RowCount, 2] = FrmViewNew.listvar;
                            FlxToolBOM[RowCount, 3] = FrmViewNew.ListSubVar;
                            FlxToolBOM[RowCount, 4] = FrmViewNew.ListSubVar1;

                            if (Convert.ToString(FlxToolBOM[RowCount - 1, 1]) != "Manfacturing")
                            {
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMTempSelect(FrmViewNew.listvar, "ItemDet");
                                if (Dt.Rows.Count > 0)
                                {
                                    FlxToolBOM[RowCount, 7] = Dt.Rows[0]["ItemShape"].ToString();
                                    FlxToolBOM[RowCount, 8] = Dt.Rows[0]["StandardName"].ToString();
                                    FlxToolBOM[RowCount, 9] = Dt.Rows[0]["GradeName"].ToString();
                                    FlxToolBOM[RowCount, 12] = Dt.Rows[0]["Length"].ToString();
                                    FlxToolBOM[RowCount, 13] = Dt.Rows[0]["Width"].ToString();
                                    FlxToolBOM[RowCount, 14] = Dt.Rows[0]["Thicness"].ToString();
                                }
                            }
                            FlxToolBOM.Cols[10].Selected = true;
                            FlxToolBOM.Cols[10].AllowEditing = true;
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }

        }

        private void FrmBOMTemplate_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "BOM Template");
            Codegen();
            SW.SWRowHeaderNocomp(FlxToolBOM);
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
        private void InsertTable(string FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtTempNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TempNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CategoryCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialShape", typeof(string)));
            DtData.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData.Columns.Add(new DataColumn("QtyinNos", typeof(double)));
            DtData.Columns.Add(new DataColumn("QtyinWeight", typeof(double)));
            DtData.Columns.Add(new DataColumn("BLength", typeof(double)));
            DtData.Columns.Add(new DataColumn("BWidth", typeof(double)));
            DtData.Columns.Add(new DataColumn("BThickness", typeof(double)));

            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TempNo"] = Convert.ToString(com);
                DRow["CategoryCode"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                DRow["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                DRow["ItemName"] = Convert.ToString(FlxToolBOM[i + 1, 3]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxToolBOM[i + 1, 4]);
                DRow["MaterialCode"] = Convert.ToString(FlxToolBOM[i + 1, 5]);
                DRow["MaterialName"] = Convert.ToString(FlxToolBOM[i + 1, 6]);
                DRow["MaterialShape"] = Convert.ToString(FlxToolBOM[i + 1, 7]);
                DRow["Standard"] = Convert.ToString(FlxToolBOM[i + 1, 8]);
                DRow["Grade"] = Convert.ToString(FlxToolBOM[i + 1, 9]);
                DRow["QtyinNos"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                DRow["QtyinWeight"] = Convert.ToDouble(FlxToolBOM[i + 1, 11]);
                DRow["BLength"] = Convert.ToDouble(FlxToolBOM[i + 1, 12]);
                DRow["BWidth"] = Convert.ToDouble(FlxToolBOM[i + 1, 13]);
                DRow["BThickness"] = Convert.ToDouble(FlxToolBOM[i + 1, 14]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.BOMTemplate(TxtTempNo.Text, txtTempName.Text, TxtTempNo.Text, FlagType, DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("Template No" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "BOM Template");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
                Codegen();

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (txtTempName.Text == "")
                {
                    MessageBox.Show("TemplateName Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtTempName.Focus();
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxToolBOM))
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        


        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void ToolBomEdit_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {

        }

        private void ToolBomEdit_MouseClick(object sender, MouseEventArgs e)
        {

        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {

        }

        private void FlxToolBOM_Enter(object sender, EventArgs e)
        {
            if (FlxToolBOM.ColSel == 2)
            {
                lblhelp1.Visible = true;
            }
            else if (FlxToolBOM.ColSel == 5)
            {
                lblhelp1.Visible = true;
            }
            else
            {
                lblhelp1.Visible = false;
            }
        }

        private void FlxToolBOM_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = FlxToolBOM.Row;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxToolBOM, FlxToolBOM.Cols.Count, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (FlxToolBOM.ColSel == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                        FrmV.Show(this);
                    }
                    else if (FlxToolBOM.ColSel == 5)
                    {

                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                            FrmV.Show(this);
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    string MatCode = Convert.ToString(FlxToolBOM[SelectedRow, 1]);
                    SW.C1RowDelete(FlxToolBOM);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) != "")
                    {
                        SW.C1RowInsert(FlxToolBOM);
                    }
                }
                SW.SWRowHeaderNocomp(FlxToolBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FlxToolBOM_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlxToolBOM.ColSel == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                        FrmV.Show(this);
                    }

                    else if (FlxToolBOM.ColSel == 5)
                    {
                        int SelectedRow = FlxToolBOM.Row;
                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxToolBOM_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }
        public void DisplayHeaderTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.BOMTempSelect(PoNo,"SelectHD");
            if (dt.Rows.Count > 0)
            {
                TxtTempNo.Text = dt.Rows[0]["TemplateNo"].ToString();
                txtTempName.Text = dt.Rows[0]["TemplateName"].ToString();
            }
        }

        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.BOMTempSelect(PoNo,"SelectDT");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[i + 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    FlxToolBOM[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxToolBOM[i + 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    FlxToolBOM[i + 1, 6] = dt.Rows[i]["MaterialName"].ToString();
                    FlxToolBOM[i + 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    FlxToolBOM[i + 1, 8] = dt.Rows[i]["Standard"].ToString();
                    FlxToolBOM[i + 1, 9] = dt.Rows[i]["Grade"].ToString();
                    if (Convert.ToString(dt.Rows[i]["QtyNos"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyNos"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 10] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["Qtykgs"]) != "")
                    {
                        FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["Qtykgs"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 11] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["BLength"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 12] = Convert.ToDouble(dt.Rows[i]["BLength"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 12] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["BWidth"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 13] = Convert.ToDouble(dt.Rows[i]["BWidth"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 13] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["BThickness"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 14] = Convert.ToDouble(dt.Rows[i]["BThickness"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 14] = "0.00";
                    }
                }

                SW.SWRowHeaderNocomp(FlxToolBOM);
            }

        }

        private void FlxToolBOM_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxToolBOM.MouseRow > 0 && FlxToolBOM.MouseCol > 0)
                {

                    if (FlxToolBOM.ColSel == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                        FrmV.Show(this);
                    }

                    else if (FlxToolBOM.ColSel == 5)
                    {
                        int SelectedRow = FlxToolBOM.Row;
                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                            FrmV.Show(this);
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWoNo_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("TemplateNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
            FrmV.ShowDialog(this);
        }

        private void TxtSWoNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TemplateNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TemplateNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "BOMTemplate");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_Enter_1(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtSWoNo_Leave_1(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void btCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Tool Maintenance", "BOM Template");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtTempNo.Focus();
                Codegen();
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.BOMTempSelect(TxtSWoNo.Text, "Get");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolBomEdit.Rows.Add();
                    ToolBomEdit[i + 1, 1] = dt.Rows[i]["TemplateNo"].ToString();
                    ToolBomEdit[i + 1, 2] = dt.Rows[i]["TemplateName"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(ToolBomEdit);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid();
        }
        public void FillGrid()
        {
            ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.BOMTempSelect(TxtSWoNo.Text, "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolBomEdit.Rows.Add();
                    ToolBomEdit[i + 1, 1] = dt.Rows[i]["TemplateNo"].ToString();
                    ToolBomEdit[i + 1, 2] = dt.Rows[i]["TemplateName"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(ToolBomEdit);
        }

        private void TblBomTemplate_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TblBomTemplate.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void ToolBomEdit_MouseClick_1(object sender, MouseEventArgs e)
        {
            int CurrentRow = ToolBomEdit.Row;

            if (ToolBomEdit.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(ToolBomEdit[CurrentRow, 1]) != "")
                    {
                        if (ToolBomEdit.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Tool Maintenance", "BOM Template");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            DisplayHeaderTable(Convert.ToString(ToolBomEdit[CurrentRow, 1]));
                            DisplayDtTable(Convert.ToString(ToolBomEdit[CurrentRow, 1]));
                            TblBomTemplate.SelectedTab = Add;
                            txtTempName.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            ToolBomEdit.Col = 1;
                        }
                        else if (ToolBomEdit.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Tool Maintenance", "BOM Template");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.BOMTempSelect(Convert.ToString(ToolBomEdit[CurrentRow, 1]), "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                ToolBomEdit.Col = 1;

                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    SW.SWCntrlsClear(this);
                                    FillGrid();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            ToolBomEdit.Col = 1;
                        }
                    }
                }
            }
        }
    }
}
