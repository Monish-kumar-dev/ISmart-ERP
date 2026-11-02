using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{

    public partial class FrmDocument : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;
        int _intIncNo;

        DataTable dt = new DataTable();

        public FrmDocument()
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
                if (TxtDocname.Text == "")
                {
                    MessageBox.Show("TxtDocname Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtDocname.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertDepartment(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertDepartment(StrFlagtype);
            }
        }


        private void InsertDepartment(String Type)
        {
            if (Type == "Insert")
            {
                CodeGen();
            }
            dt.Rows.Clear();

            dt = BL.DocumentmasterMaster(TxtDocNo.Text, TxtDocname.Text, TxtDep.Text, SWOT_MFG.MdlAuto.StrUserName,
             (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, Convert.ToString(_intIncNo));

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Document Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
              //  DataTable DtSelect = new DataTable();
              //  DtSelect = BL.DeleteDepartmentMaster("", "DepartmentAutoComplete");
                //   SW.SWSetAutoCompleteTextBox(TxtDepartmentName, DtSelect);
                //*****//
                FillGrid1();
                // AutoDepartmentCode();
                // TxtDepartmentCode.Focus();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void AutoDepartmentCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {

                string TmpStr;
                DataTable Dt1 = new DataTable();
                Dt1 = BL.DeleteDepartmentMaster("", "MaxDpCode");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String DepCode = "DP" + TmpInc;
                        TxtDocNo.Text = DepCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String DepCode = "DP" + TmpInc.ToString();
                        TxtDocNo.Text = DepCode.ToString();
                    }
                }
            }
        }

        private void FrmDocument_Load(object sender, EventArgs e)
        {
            //AutoDepartmentCode();
            CodeGen();
            FillGrid();

        }

        protected void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_DocumenttMaster", "IncNo", "", "", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtDocNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            // txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
        }
        private void FillGrid()
        {
            //GrdDeprtment.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DocumentmasterMaster("", "", "", "", "", "EditFill", "");
            if (SelectDtData.Rows.Count > 0)
            {
                //GrdUOM.AutoGenerateColumns = false;
                //GrdUOM.DataSource = SelectDtData;
                //SW.SWRowHeaderNo(GrdUOM);

                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdUOM.Rows.Add();
                    GrdUOM.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["DocumentCode"].ToString();
                    GrdUOM.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DocumentName"].ToString();
                    // GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
                }
            }

        }
        private void FillGrid1()
        {
            //GrdDeprtment.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DocumentmasterMaster("", "", "", "", "", "Edit", "");
            if (SelectDtData.Rows.Count > 0)
            {
                //GrdUOM.AutoGenerateColumns = false;
                //GrdUOM.DataSource = SelectDtData;
                //SW.SWRowHeaderNo(GrdUOM);

                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    //GrdUOM.Rows.Add();
                    GrdUOM.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["DocumentCode"].ToString();
                    GrdUOM.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DocumentName"].ToString();
                    // GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
                }
            }
        }
        private void GrdUOM_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdUOM.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdUOM.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        TxtDocNo.Text = Convert.ToString(GrdUOM.CurrentRow.Cells[0].Value);
                        TxtDocname.Text = Convert.ToString(GrdUOM.CurrentRow.Cells[1].Value);
                        TxtDep.Text = Convert.ToString(GrdUOM.CurrentRow.Cells[1].Value);
                        // CmbDivision.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value);
                        // TmpInc = SW.SWGet_Name("IncNo", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartmentCode.Text);
                        // TxtDepartmentName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdUOM.CurrentCell.ColumnIndex == 3)
                    {

                        {
                            //
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.DocumentmasterMaster(Convert.ToString(GrdUOM.CurrentRow.Cells[0].Value), "", "", "", "", "Delete", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    //***Auto Complete
                                    //  DataTable DtSelect = new DataTable();
                                    //  DtSelect = BL.DeleteDepartmentMaster("", "DepartmentAutoComplete");
                                    //  SW.SWSetAutoCompleteTextBox(TxtDepartmentName, DtSelect);
                                    SW.SWCntrlsClear(this);
                                    FillGrid1();
                                    CodeGen();
                                    //*****//
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                //AutoDepartmentCode();
                                FillGrid1();
                                CodeGen();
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

        private void TxtDep_DoubleClick(object sender, EventArgs e)
        {

            try
            {

                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmDocument");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MaterialSpec":
                        //SW.SWComSearch("select Distinct a.ItemCode,b.ItemName,a.MainGroupCode,MainGroupName, a.SubGroupCode,SubGroupName, a.UOM from Tbl_ItemSpecification a,tbl_itemhd b,Tbl_MainGroup c,Tbl_ItemSubGroup d where a.ItemCode=b.ItemCode and a.MainGroupCode=c.MainGroupCode and a.SubGroupCode=d.SubGroupCode ", "MaterialSpec", "ItemCode", "ItemName", this, "where", "Material Code", "Material Name", "Asc", "GroupCode", "Group Code", "GroupName", "Group Name", "UOM", "UOM", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_FlowProcessHd a,Tbl_ItemHd b where a.Itemcode=b.ItemCode", "FlowPartNo", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select Distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ItemSpecification a,tbl_itemhd b where a.ItemCode=b.ItemCode", "MaterialSpec", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Material":
                        //SW.SWComSearch("select distinct ItemCode,ItemName,MainGroup,MainGroupName,SubGroup,SubGroupName,UOM from Tbl_ItemHd a,Tbl_MainGroup b,Tbl_ItemSubGroup c where a.MainGroup=b.MainGroupCode and a.SubGroup=c.SubGroupCode  and a.MainGroup=c.MainGroupCode and ItemCode not in (Select ItemCode from Tbl_ItemSpecification)", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "MainGroup", "Group Code", "MainGroupName", "Group Name", "SubGroup", "Sub Group Code", "SubGroupName", "Sub Group Name", "UOM", "UOM", "", 0, "");
                        SW.SWComSearch("select ItemCode,ItemName,MainGroupName,SubGroupName,UOM,CustomerPartNo from ViwItemCheck ", "Material", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "MainGroupName", "MainGroup Name", "SubGroupName", "SubGroup Name", "UOM", "UOM", "CustomerPartNo", "CustomerPart No", "", "", "", 0, "");

                        break;

                    case "Department":
                        SW.SWComSearch("select distinct departmentCode,DepartmentName from Tbl_DepartmentMaster", "Department", "departmentCode", "", this, "", "departmentCode", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Document":
                        SW.SWComSearch("select distinct DocumentCode,DocumentName from Tbl_DocumenttMaster", "Document", "DocumentCode", "", this, "", "DocumentCode", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Department":
                        TxtDep.Text = FrmView.listvar;
                        break;


                    case "Document":
                        TxtSUOMCode.Text = FrmView.listvar;
                        break;

                    //case "Material":
                    //    //select ItemCode,ItemName,MainGroupName,SubGroupName,UOM,CustomerPartNo from ViwItemCheck 
                    //    TxtMatcode.Text = FrmView.listvar;
                    //    TxtMatname.Text = FrmView.ListSubVar;
                    //    //TxtMainGroupcode.Text = FrmView.ListSubVar1;
                    //    //TxtMainGroupName.Text = SW.SWGet_Name("MainGroup", "ViwItemCheck", "MainGroupName", FrmView.ListSubVar1);

                    //    TxtMainGroupName.Text = FrmView.ListSubVar1;
                    //    TxtMainGroupcode.Text = SW.SWGet_Name("MainGroup", "ViwItemCheck", "MainGroupName", FrmView.ListSubVar1);

                    //    TxtSubGroupname.Text = FrmView.ListSubVar2;
                    //    TxtSubGroupcode.Text = SW.SWGet_Name("SubGroup", "ViwItemCheck", "SubGroupName", FrmView.ListSubVar2);
                    //    //FrmView.ListSubVar3;
                    //    Txtuom.Text = FrmView.ListSubVar3;
                    //    GrdMatSpec.Focus();
                    //    break;

                    //case "Character":
                    //    int RowCount = GrdMatSpec.RowCount;
                    //    if ((GrdMatSpec.CurrentCell.RowIndex + 1) == RowCount)
                    //    {

                    //        RowCount = GrdMatSpec.RowCount;
                    //        GrdMatSpec.Rows.Add();
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[2].Selected = true;
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[3].Value = "-";
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[5].Value = "+";
                    //        GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount - 1].Cells[1];
                    //    }
                    //    else
                    //    {
                    //        GrdMatSpec.CurrentRow.Cells[1].Value = FrmView.listvar;
                    //        GrdMatSpec.CurrentRow.Cells[2].Selected = true;
                    //        GrdMatSpec.CurrentRow.Cells[3].Value = "-";
                    //        GrdMatSpec.CurrentRow.Cells[5].Value = "+";
                    //        GrdMatSpec.CurrentCell = GrdMatSpec.CurrentRow.Cells[1];
                    //    }
                    //    break;

                    //case "MethodCheck":
                    //    RowCount = GrdMatSpec.RowCount;
                    //    if ((GrdMatSpec.CurrentCell.RowIndex + 1) == RowCount)
                    //    {
                    //        RowCount = GrdMatSpec.RowCount;
                    //        GrdMatSpec.Rows.Add();
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                    //        GrdMatSpec.Rows[RowCount].Cells[1].Selected = true;
                    //        GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount].Cells[1];
                    //    }
                    //    else
                    //    {
                    //        RowCount = GrdMatSpec.RowCount;
                    //        GrdMatSpec.CurrentRow.Cells[8].Value = FrmView.listvar;
                    //        GrdMatSpec.Rows[RowCount - 1].Cells[1].Selected = true;
                    //        GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount - 1].Cells[1];
                    //    }
                    //    break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSUOMCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                {
                    Callsearch("Document");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmDocument");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSUOMCode_TextChanged(object sender, EventArgs e)
        {


            if (TxtSUOMCode.Text != "")
            {
                GrdUOM.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.DocumentmasterMaster(TxtSUOMCode.Text, "", "", "", "", "select", "");
                if (SelectDtData.Rows.Count > 0)
                {
                    //GrdDeprtment.AutoGenerateColumns = false;
                    //GrdDeprtment.DataSource = SelectDtData;
                    //SW.SWRowHeaderNo(GrdDeprtment);

                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdUOM.Rows.Add();
                        GrdUOM.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["DocumentCode"].ToString();
                        GrdUOM.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DocumentName"].ToString();
                        // GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
                    }
                }

            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSUOMCode.Clear();
            FillGrid1();

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Document Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                   // AutoDepartmentCode();
                    //TxtDepartmentCode.Focus();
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
    }
}
        
    

        


   

