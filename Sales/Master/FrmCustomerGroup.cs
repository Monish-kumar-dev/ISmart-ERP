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
    public partial class FrmCustomerGroup : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, TmpInc, StrErrorResult;
        String ErrorResult;
        int _intInc_No;
        public FrmCustomerGroup()
        {
            InitializeComponent();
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
                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(FlxGrdCustItemMap)))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_CustomerGroupMaster", "IncNo", "", "", "", "");               
                TmpInc = Convert.ToString(String.Format("{0:D3}", _intInc_No));
                TxtCustGroupCode.Text = "CG" + TmpInc;
            }

        }

        private void InsertTable(string FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerGroupCode", typeof(string)));
            for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CustomerGroupCode"] = TxtCustGroupCode.Text;
                DRow["CustomerCode"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 1]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.CustomerGroupMaster(TxtCustGroupCode.Text, TxtCustGroupName.Text, FlagType, DtAllocate,_intInc_No);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Customer Group Code" + " " + TxtCustGroupCode.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SetFunctionalrights("Marketing", "Customer Group Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Customer Group Master");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
              
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Cust":
                    SW.SWComSearch("MarketingCallSearch", "CUSTOMERGROUPMASTER", "Cust", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;
                case "Edit":
                    SW.SWComSearch("MarketingCallSearch", "CUSTOMERGROUPMASTEREdit", "Edit", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Cust":
                    int CurRow = FlxGrdCustItemMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                    {

                        FlxGrdCustItemMap[CurRow, 1] = FrmViewNew.listvar;
                        FlxGrdCustItemMap[CurRow, 2] = FrmViewNew.ListSubVar;
                    }
                    else
                    {
                        MessageBox.Show("This Customer code Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    break;
                case "Edit":
                    txtEdit.Text = FrmViewNew.listvar;
                    break;

            }
        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                Callsearch("Cust");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
                FrmV.ShowDialog(this);
            }
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Cust");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (FlxGrdCustItemMap.ColSel == 1)
                {
                    Callsearch("Cust");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
                    FrmV.ShowDialog(this);
                }

            }
        }

        private void FrmCustomerGroup_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Group Master");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
        }

        private void FillGrid()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectCustomerGroupMaster("FillGrid", "");
            FlxEdit.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxEdit.Rows.Add();
                    FlxEdit[i + 1, 1] = Dt.Rows[i]["CustomerGroupCode"];
                    FlxEdit[i + 1, 2] = Dt.Rows[i]["CustomerGroupName"];
                }
            }
            SW.SWRowHeaderNocomp(FlxEdit);
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                StrAction = "Cancel";
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                FillGrid();
            }
        }

        private void FlxEdit_MouseClick(object sender, MouseEventArgs e)
        {
            //if (FlxEdit.MouseRow > 0)
            //{
            //    int CurrentRow = FlxEdit.Row;
            //    if (CurrentRow >= 1)
            //    {
            //        if (Convert.ToString(FlxEdit[CurrentRow, 1]) != "" || Convert.ToString(FlxEdit[CurrentRow, 1]) != null)
            //        {
            //            if (FlxEdit.ColSel == 3)
            //            {
            //                SW.SetFunctionalrights("Marketing", "Customer Group Master");
            //                StrAction = "Update";
            //                BtnSubmit.Text = "&Update";

            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.SelectCustomerGroupMaster("TextChanged", Convert.ToString(FlxEdit[CurrentRow, 1]));

            //                TxtCustGroupCode.Text = Convert.ToString(FlxEdit[CurrentRow, 1]);
            //                TxtCustGroupName.Text = Convert.ToString(FlxEdit[CurrentRow, 2]);
            //                FlxGrdCustItemMap.Rows.Count = 1;
            //                for (int i = 0; i < DeleteDtData.Rows.Count; i++)
            //                {
            //                    FlxGrdCustItemMap.Rows.Add();
            //                    FlxGrdCustItemMap[i + 1, 1] = DeleteDtData.Rows[i]["CustomerCode"];
            //                    FlxGrdCustItemMap[i + 1, 2] = DeleteDtData.Rows[i]["Customername"];
            //                }

            //                    tabControl1.SelectedTab = Add;
            //                SW.SWFormButtonStatus(this, "Update");
            //                FlxEdit.Col = 1;
            //            }
            //        }
            //        else if (FlxEdit.ColSel == 4)
            //        {
            //            SW.SetFunctionalrights("Marketing", "Customer Group Master");
            //            StrAction = "Delete";
            //            if (MdlAuto.StrDelete == "0")
            //            {
            //                MessageBox.Show("Delete not allowed", CompanyName);
            //                return;
            //            }
            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.SelectCustomerGroupMaster("Delete", Convert.ToString(FlxEdit[CurrentRow, 1]));
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

            //                    SW.SWCntrlsClear(this);
            //                    FlxGrdCustItemMap.Rows.Count = 1;
            //                    FlxGrdCustItemMap.Rows.Count = 2;
            //                    FillGrid();
                              
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //            FlxEdit.Col = 1;
            //        }
            //    }
            //}

        }

        private void txtEdit_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Edit");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
            FrmV.ShowDialog(this);
        }

        private void txtEdit_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Edit");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtEdit_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Edit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerGroup");
                FrmV.ShowDialog(this);
            }
        }

        private void txtEdit_TextChanged(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectCustomerGroupMaster("FillGrid1", txtEdit.Text);
            FlxEdit.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxEdit.Rows.Add();
                    FlxEdit[i + 1, 1] = Dt.Rows[i]["CustomerGroupCode"];
                    FlxEdit[i + 1, 2] = Dt.Rows[i]["CustomerGroupName"];
                }
            }
        }

        private void FlxEdit_Click(object sender, EventArgs e)
        {
            if (FlxEdit.MouseRow > 0)
            {
                int CurrentRow = FlxEdit.Row;
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(FlxEdit[CurrentRow, 1]) != "" || Convert.ToString(FlxEdit[CurrentRow, 1]) != null)
                    {
                        if (FlxEdit.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Marketing", "Customer Group Master");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";

                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectCustomerGroupMaster("TextChanged", Convert.ToString(FlxEdit[CurrentRow, 1]));

                            TxtCustGroupCode.Text = Convert.ToString(FlxEdit[CurrentRow, 1]);
                            TxtCustGroupName.Text = Convert.ToString(FlxEdit[CurrentRow, 2]);
                            FlxGrdCustItemMap.Rows.Count = 1;
                            for (int i = 0; i < DeleteDtData.Rows.Count; i++)
                            {
                                FlxGrdCustItemMap.Rows.Add();
                                FlxGrdCustItemMap[i + 1, 1] = DeleteDtData.Rows[i]["CustomerCode"];
                                FlxGrdCustItemMap[i + 1, 2] = DeleteDtData.Rows[i]["Customername"];
                            }

                            tabControl1.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            FlxEdit.Col = 1;
                        }
                        else if (FlxEdit.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Marketing", "Customer Group Master");
                            StrAction = "Delete";
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (SW.ChkReverseData("This Customer Group Code", "Tbl_ProductDetailsHd", "CustomerCode", Convert.ToString(FlxEdit[CurrentRow, 1]), "", "", "Product Price"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectCustomerGroupMaster("Delete", Convert.ToString(FlxEdit[CurrentRow, 1]));
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                        SW.SWCntrlsClear(this);
                                        FlxGrdCustItemMap.Rows.Count = 1;
                                        FlxGrdCustItemMap.Rows.Count = 2;
                                        FillGrid();

                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                }
                            }
                            FlxEdit.Col = 1;
                        }
                    }
                }
            }
        }
    }
}
