using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmToolMaterialIssue : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        int _intInc_No;
        String StrAction, ErrorResult, StrErrorResult;
        public FrmToolMaterialIssue()
        {
            InitializeComponent();
        }

        private void FrmToolBOM_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Material Issue");
            FlxToolBOM.Rows[0].Height = 25;
            SW.SWRowHeaderNocomp(FlxToolBOM);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }

        private void CodeGenNew()
        {
            try
            {
                if (Btnsubmit.Text == "&Submit")
                {

                    if (TxtLocCode.Text != "")
                    {
                        txtAccyr.Text = MdlAuto.StrAccYearNew;
                        _intInc_No = SW.SWGetMaxCode("Tbl_MatIssHd", "IncNo", "LocationCode", "AccYear", txtAccyr.Text, TxtLocCode.Text);
                        TxtissueNo.Text = "MI" + Convert.ToString(string.Format("{0:D5}", _intInc_No));
                        TxtIssueDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LOCATION":
                    SW.SWComSearch("T002_ToolBomCallSearch", "LOCATION", "LOCATION", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToolRequest":
                    SW.SWComSearch("T002_ToolBomCallSearch", "ToolRequest", "ToolRequest", TxtLocCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "TempCode":
                    SW.SWComSearch("T002_ToolBomCallSearch", "TempCode", "TempCode", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToolMatIssLoc":
                    SW.SWComSearch("T002_ToolBomCallSearch", "ToolMatIssLoc", "ToolMatIssLoc", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToolEMatIssue":
                    SW.SWComSearch("T002_ToolBomCallSearch", "ToolEMatIssue", "ToolEMatIssue", "", "", "", "", "", "", "", "", "");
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

                case "LOCATION":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    CodeGenNew();
                    break;
                case "ToolRequest":
                    TxtRequestNo.Text = FrmViewNew.listvar;
                    TxtRequestDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtWoNo.Text = FrmViewNew.ListSubVar1;
                    TxtWoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar2).ToString("dd/MM/yyyy");
                    TxtItemCode.Text = FrmViewNew.ListSubVar3;
                    TxtItemName.Text = FrmViewNew.ListSubVar4;
                    TxtQuantity.Text = FrmViewNew.ListSubVar5;
                    FlxToolBOM.Rows.Count = 1;
                    FillData(TxtRequestNo.Text);
                   
                    break;
                case "TempCode":
                   
                    FlxToolBOM.Rows.Count = 1;
                    FlxToolBOM.Rows.Count = 2;
                    break;
                case "ToolMatIssLoc":
                    TxtSLoc.Text = FrmViewNew.listvar;
                    TxtsLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "ToolEMatIssue":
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
                        Dt = BL.ToolBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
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
                        FlxToolBOM[CurrentRow , 5] = FrmViewNew.listvar;
                        FlxToolBOM[CurrentRow , 6] = FrmViewNew.ListSubVar;
                        DataTable Dt = new DataTable();
                        Dt = BL.ToolBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                        if (Dt.Rows.Count > 0)
                        {
                            FlxToolBOM[CurrentRow , 7] = Dt.Rows[0]["ItemShape"].ToString();
                            FlxToolBOM[CurrentRow , 8] = Dt.Rows[0]["StandardName"].ToString();
                            FlxToolBOM[CurrentRow , 9] = Dt.Rows[0]["GradeName"].ToString();
                            FlxToolBOM[CurrentRow , 12] = Dt.Rows[0]["Length"].ToString();
                            FlxToolBOM[CurrentRow , 13] = Dt.Rows[0]["Width"].ToString();
                            FlxToolBOM[CurrentRow , 14] = Dt.Rows[0]["Thicness"].ToString();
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
                                    Dt = BL.ToolBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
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
                                    Dt = BL.ToolBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                                    if (Dt.Rows.Count > 0)
                                    {
                                        FlxToolBOM[RowCount , 7] = Dt.Rows[0]["ItemShape"].ToString();
                                        FlxToolBOM[RowCount , 8] = Dt.Rows[0]["StandardName"].ToString();
                                        FlxToolBOM[RowCount , 9] = Dt.Rows[0]["GradeName"].ToString();
                                        FlxToolBOM[RowCount , 12] = Dt.Rows[0]["Length"].ToString();
                                        FlxToolBOM[RowCount , 13] = Dt.Rows[0]["Width"].ToString();
                                        FlxToolBOM[RowCount , 14] = Dt.Rows[0]["Thicness"].ToString();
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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LOCATION");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblLocHlp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblLocHlp.Visible = false;
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MatReqWorkOrderNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("MatReqWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MatReqWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtWoNo_Enter(object sender, EventArgs e)
        {
            LblWHlp.Visible = true;
        }

        private void TxtWoNo_Leave(object sender, EventArgs e)
        {
            LblWHlp.Visible = false;
        }

        private void TxtTmpCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TempCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtTmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TempCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtTmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TempCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }
        public void DisplayHeaderTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.ToolMatIssueSelect("SelectHD", "", PoNo, "", "");
            if (dt.Rows.Count > 0)
            {
                TxtWoNo.Text = PoNo.ToString();
                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "tbl_location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                TxtRequestNo.Text = dt.Rows[0]["RequestNo"].ToString();
                TxtRequestDate.Text = (Convert.ToDateTime(dt.Rows[0]["RequestDate"]).ToString("dd/MM/yyyy"));
                TxtWoNo.Text = SW.SWGet_Name("JobInitiationNo", "Tbl_MatReqHd", "ReqNo", dt.Rows[0]["RequestNo"].ToString());
                TxtWoDate.Text = (Convert.ToDateTime(SW.SWGet_Name("JobInitiationDate", "Tbl_MatReqHd", "ReqNo", dt.Rows[0]["RequestNo"].ToString())).ToString("dd/MM/yyyy"));
                TxtItemCode.Text = SW.SWGet_Name("Itemcode", "Tbl_InternalWorkOrder", "InternalWono", TxtWoNo.Text);
                TxtItemName.Text = SW.SWGet_Name("ItemName", "tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                TxtQuantity.Text = SW.SWGet_Name("Quantity", "Tbl_InternalWorkOrder", "InternalWono", TxtWoNo.Text); 
            }
        }

        public void FillData(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolMatIssueSelect("FillData", "", PoNo, "", "");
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
                    if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 10] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    {
                        FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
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
                    FlxToolBOM[i + 1, 15] = Convert.ToDouble(dt.Rows[i]["RequestQty"].ToString());
                    if (dt.Rows[i]["CategoryCode"].ToString() == "Manfacturing")
                    {
                        FlxToolBOM[i + 1, 16] = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", dt.Rows[i]["MaterialCode"].ToString(), "LocationCode", TxtLocCode.Text);
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 16] = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", dt.Rows[i]["ItemCode"].ToString(), "LocationCode", TxtLocCode.Text);
                    }

                    
                }

                SW.SWRowHeaderNocomp(FlxToolBOM);
            }

        }


        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolMatIssueSelect("SelectDT", "", PoNo, "", "");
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
                    if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    {
                        FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    }
                    else
                    {
                        FlxToolBOM[i + 1, 10] = "0.00";
                    }
                    if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    {
                        FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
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
                    FlxToolBOM[i + 1, 15] = dt.Rows[i]["RequestQty"].ToString();
                    FlxToolBOM[i + 1, 16] = dt.Rows[i]["StockQty"].ToString();
                    FlxToolBOM[i + 1, 17] = dt.Rows[i]["IssueQty"].ToString();
                    
                }

                SW.SWRowHeaderNocomp(FlxToolBOM);
            }

        }

        private void TxtTmpCode_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtTmpCode_Leave(object sender, EventArgs e)
        {
          
        }

        private void ChkTmplate_CheckedChanged(object sender, EventArgs e)
        {
           
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectTemp", TxtLocCode.Text, TxtWoNo.Text, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 2] = dt.Rows[i]["Itemcode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 6] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 8] = dt.Rows[i]["Standard"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 9] = dt.Rows[i]["Grade"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 10] = dt.Rows[i]["QtyNos"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 11] = dt.Rows[i]["Qtykgs"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 12] = dt.Rows[i]["BLength"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 13] = dt.Rows[i]["BWidth"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 14] = dt.Rows[i]["Bthickness"].ToString();
                }
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Tool Maintenance", "Tool Material Issue");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                Btnsubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocCode.Focus();
             //   ChkTmplate.Checked = false;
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
        private void InsertTable(string FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocCode.Text + TxtissueNo.Text + '/' + txtAccyr.Text;
            String InternalWo = TxtWoNo.Text;
            string Item = TxtItemCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("IssueNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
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
            DtData.Columns.Add(new DataColumn("RequestQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("IssueQty", typeof(double)));

            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(FlxToolBOM[i + 1, 17]) > 0)
                {
                    DRow = DtData.NewRow();
                    DRow["IssueNo"] = Convert.ToString(com);
                    DRow["InternalWoNo"] = Convert.ToString(InternalWo);
                    DRow["FGItemCode"] = Convert.ToString(Item);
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
                    DRow["RequestQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 15]);
                    DRow["StockQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 16]);
                    DRow["IssueQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 17]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            dt = BL.InsertToolMatIssue(TxtLocCode.Text, TxtLocCode.Text + TxtissueNo.Text + '/' + txtAccyr.Text, TxtIssueDate.Text, TxtRequestNo.Text, TxtRequestDate.Text, _intInc_No.ToString(), SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), FlagType, DtAllocate, MdlAuto.SystemIP, MdlAuto.StrAccYearNew);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("Tool Material Issue" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);

                SW.SetFunctionalrights("Tool Maintenance", "Tool Material Issue");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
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

        private void FlxToolBOM_Click(object sender, EventArgs e)
        {
            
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBom");
                        FrmV.Show(this);
                    }
                    else if (FlxToolBOM.ColSel == 5)
                    {

                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBom");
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
                    if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) !="")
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBom");
                        FrmV.Show(this);
                    }

                    else if (FlxToolBOM.ColSel == 5)
                    {
                        int SelectedRow = FlxToolBOM.Row;
                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBom");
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

        private void TbCtrlBom_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlBom.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    Btnsubmit.Text = "&Submit";
                }
            }
        }
        private void FillGrid()
        {
            ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolMatIssueSelect("Fillgrid", TxtSLoc.Text, TxtSWoNo.Text, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolBomEdit.Rows.Add();
                    ToolBomEdit[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    ToolBomEdit[i + 1, 2] = dt.Rows[i]["IssueNo"].ToString();
                    ToolBomEdit[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                }
            }

            SW.SWRowHeaderNocomp(ToolBomEdit);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolMatIssueSelect("Get", TxtSLoc.Text, TxtSWoNo.Text, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolBomEdit.Rows.Add();
                    ToolBomEdit[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    ToolBomEdit[i + 1, 2] = dt.Rows[i]["IssueNo"].ToString();
                    ToolBomEdit[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["IssueDate"]).ToString("dd/MM/yyyy");
                }
            }

            SW.SWRowHeaderNocomp(ToolBomEdit);
        }

        private void ToolBomEdit_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(ToolBomEdit);
            ToolBomEdit.Select(1, 1);
        }

        private void ToolBomEdit_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = ToolBomEdit.Row;

            if (ToolBomEdit.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(ToolBomEdit[CurrentRow, 2]) != "")
                    {
                        if (ToolBomEdit.ColSel == 4)
                        {

                            SW.SetFunctionalrights("Tool Maintenance", "Tool Material Issue");
                            StrAction = "Update";
                            Btnsubmit.Text = "&Update";
                            TxtLocCode.Text = (Convert.ToString(ToolBomEdit[CurrentRow, 1]));
                            string sp = (Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                        
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtissueNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocCode.Text.ToString().Length));
                            txtAccyr.Text = sps[1];
                            DisplayHeaderTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplayDtTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            TbCtrlBom.SelectedTab = Add;
                            TxtLocCode.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            ToolBomEdit.Col = 1;
                        }
                        else if (ToolBomEdit.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Tool Maintenance", "Tool Material Issue");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            //String Reqno=SW.SWGet_Name("RequestNo","Tbl_MatIssHd","IssueNo",Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            //string wono = SW.SWGet_Name("JobInitiationNo", "Tbl_matreqHd", "ReqNo", Reqno);
                            //if (SW.ChkReverseData("This Internal Work Order", "Tbl_ToolPrdEntHd", "InternalWoNo", wono, "", "", "Tool Production Entry"))
                            //{
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.ToolMatIssueSelect("Delete", Convert.ToString(ToolBomEdit[CurrentRow, 1]), Convert.ToString(ToolBomEdit[CurrentRow, 2]), "", "");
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
                            }
                            ToolBomEdit.Col = 1;
                       // }
                    }
                }
            }
        }

        private void TxtSLoc_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolMatIssLoc");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtSLoc_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToolMatIssLoc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtSLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolMatIssLoc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolEMatIssue");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToolEMatIssue");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolEMatIssue");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtSLoc_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSLoc_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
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

        private void FlxToolBOM_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                        FrmV.Show(this);
                    }

                    else if (FlxToolBOM.ColSel == 5)
                    {
                        int SelectedRow = FlxToolBOM.Row;
                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "Manfacturing")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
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

        private void FlxToolBOM_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(FlxToolBOM[i + 1, 15]) < Convert.ToDouble(FlxToolBOM[i + 1, 17]))
                {
                    MessageBox.Show("Request Qty is Greater than Total Qty");
                    FlxToolBOM[i + 1, 17] = 0.00;
                    return;
                }
                if (Convert.ToDouble(FlxToolBOM[i + 1, 16]) < Convert.ToDouble(FlxToolBOM[i + 1, 17]))
                {
                    MessageBox.Show("Request Qty is Greater than Total Qty");
                    FlxToolBOM[i + 1, 17] = 0.00;
                    return;
                }

            }
        }

        private void TxtRequestNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolRequest");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
            FrmV.ShowDialog(this);
        }

        private void TxtRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToolRequest");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolRequest");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolMatIssue");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

    }
}
