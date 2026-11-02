using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FinishedGoodCategory : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, FlagType,StrDeleteErrorResult;
        Blayer BL = new Blayer();
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataSet dt = new DataSet();
        DataSet Ds1 = new DataSet();
        DataRow DRow;
        int IncNo;
        
        public FinishedGoodCategory()
        {
            InitializeComponent();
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
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {


            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
           
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShortName", typeof(string)));
            DtData.Columns.Add(new DataColumn("TypeOfCategory", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            for (int i = 1; i < FlexGrdCategory.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["Category"] = TxtCategory.Text;
                DRow["ShortName"] = TxtShortName.Text;
                DRow["EntryNo"] = TxtEntryNo.Text;
                DRow["TypeOfCategory"] = Convert.ToString(FlexGrdCategory[i, 1]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ShortName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("OrderNo", typeof(Int32)));

            for (int i = 1; i < FlexGrdSpecification.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["Category"] = TxtCategory.Text;
                DRow1["ShortName"] = TxtShortName.Text;
                DRow1["EntryNo"] = TxtEntryNo.Text;
                DRow1["Specification"] = Convert.ToString(FlexGrdSpecification[i, 1]);
                DRow1["OrderNo"] = Convert.ToInt32(FlexGrdSpecification[i, 2]);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

            }

            DataTable DtData2 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ShortName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(String)));

            for (int i = 1; i < C1FlexOperation.Rows.Count; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["Category"] = TxtCategory.Text;
                DRow2["ShortName"] = TxtShortName.Text;
                DRow2["EntryNo"] = TxtEntryNo.Text;
                DRow2["OperationCode"] = Convert.ToString(C1FlexOperation[i, 1]);          
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;

            }

            DtInsert = BL.FinishedGoodCategory(TxtCategory.Text, TxtShortName.Text, TxtEntryNo.Text, DtAllocate, DtAllocate1,
                SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), SWOT_MFG.MdlAuto.SystemIP, IncNo, FlagType, DtAllocate2, TxtBussinessVertical.Text, TxtsubGroup.Text);

            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

            BtnSubmit.Text = "&Submit";



            SW.SetFunctionalrights("Marketing", "Category");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            DtData.Rows.Clear();
            DtData2.Rows.Clear();
            TxtCategory.Clear();
            TxtShortName.Clear();
            TxtCategory.Focus();
            TxtBussinessVertical.Clear();
            TxtsubGroup.Clear();
            Codegen();
            FlexGrdSpecification.Rows.Count = 1;
            FlexGrdSpecification.Rows.Count = 2;
            FlexGrdCategory.Rows.Count = 1;
            FlexGrdCategory.Rows.Count = 2;
            C1FlexOperation.Rows.Count = 1;
            C1FlexOperation.Rows.Count = 2;  
            //FlexChemical.Rows.Count = 1;
            //FlexChemical.Rows.Count = 2;



        }

        private void Codegen()
        {

            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_FinishedGoodType", "IncNo", "Category", TxtCategory.Text, "ShortName", TxtShortName.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D4}", IncNo));
            }


        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Type":
                    SW.SWComSearch("select distinct EntryNo,Category,ShortName from Tbl_FinishedGoodType ", "Type", "EntryNo", "Category", this, "", "Entry No", "Category", "Desc", "ShortName", "ShortName", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "Specification":
                //    SW.SWComSearch("select distinct Category,ShortName from Tbl_FinishedGoodSpecification", "Type", "Category", "ShortName", this, "", "Category", "ShortName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;


                case "BussinessVertical":
                    SW.SWComSearch("select distinct BusinessVerticalCode,BusinessVerticalName from Tbl_businessVertical", "BussinessVertical", "BusinessVerticalCode", "BusinessVerticalName", this, "", "Business Vertical Code", "Business Vertical Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                        case "Group":
                    SW.SWComSearch("select distinct SubGroupCode,SubGroupName from Tbl_ItemSubGroup", "Group", "SubGroupCode", "SubGroupName", this, "", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                        case "Operation":
                    SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                   case "Category":
                    SW.SWComSearch("select CategoryCode,CategoryName from Tbl_Category", "Category", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Type":
                        TxtEdEntry.Text = FrmView.listvar;
                        TxtEdCat.Text = FrmView.ListSubVar;
                        break;
                    case "BussinessVertical":
                        TxtBussinessVertical.Text = FrmView.listvar;
                        break;
                    case "Group":
                        TxtsubGroup.Text = FrmView.listvar;     
                        break;
                    case "Category":
                        TxtCategory.Text = FrmView.ListSubVar;
                        TxtShortName.Text = FrmView.listvar;

                        break;

                    case "Operation":
                        if (SW.SWFlexGridCheckReapted(C1FlexOperation, FrmView.listvar ,1))
                        {
                            C1FlexOperation[C1FlexOperation.RowSel, 1] = FrmView.listvar;
                        }

                        else
                        {
                            MessageBox.Show("This OperationCode Already Exist", SW.strCompanyName);
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            FlxGrdFinished.Rows.Count = 1;

            DataTable dt1 = new DataTable();
            dt1 = BL.FinishedGoodCategory("", "", TxtEntryNo.Text, "Type1");

            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count ; i++)
                {
                    FlxGrdFinished.Rows.Add();
                    FlxGrdFinished[i + 1, 1] = dt1.Rows[i]["EntryNo"].ToString();
                    FlxGrdFinished[i + 1, 2] = dt1.Rows[i]["Category"].ToString();
                    FlxGrdFinished[i + 1, 3] = dt1.Rows[i]["ShortName"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdFinished);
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
                    //if (SW.ChkReverseData("This Category", "Tbl_EnquiryDt", "Category", TxtCategory.Text, "", "", "customer Enqiury") == false)
                    //{
                    //    return;
                    //}
                   
                    //else
                    //{
                        StrAction = "Update";
                    //}
                }
               

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);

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
                SW.SetFunctionalrights("Marketing", "Category");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, "StrAction");
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                TxtCategory.Clear();
                TxtShortName.Clear();
                TxtBussinessVertical.Clear();
                TxtsubGroup.Clear();
                FlexGrdSpecification.Rows.Count = 1;
                FlexGrdSpecification.Rows.Count = 2;
                FlexGrdCategory.Rows.Count = 1;
                FlexGrdCategory.Rows.Count = 2;
                C1FlexOperation.Rows.Count = 1;
                C1FlexOperation.Rows.Count = 2;  
                //FlexChemical.Rows.Count = 1;
                //FlexChemical.Rows.Count = 2;
                BtnSubmit.Text = "&Submit";

            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FinishedGoodCategory_Load(object sender, EventArgs e)
        {
            Codegen();
            SW.SetFunctionalrights("Marketing", "Category");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWRowHeaderNocomp(FlexGrdCategory);
            SW.SWRowHeaderNocomp(FlexGrdSpecification);
            SW.SWRowHeaderNocomp(FlxGrdFinished);
        }

        private void TxtEdCat_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Type");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEdCat_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEdCat_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ccczzzz");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FlxGrdFinished_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdFinished_MouseClick(object sender, MouseEventArgs e)
        {
            //int i;
            int selectedRow = FlxGrdFinished.Row;
            int CurrentRow = FlxGrdFinished.Row;
            int CurrentRow1 = FlxGrdFinished.MouseRow;
            if (Convert.ToString(FlxGrdFinished[CurrentRow, 1]) != "")
            {
                if (FlxGrdFinished.ColSel == 4)
                {
                    SW.SetFunctionalrights("Marketing", "Category");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    FlexGrdCategory.Rows.Count = 1;
                    FlexGrdSpecification.Rows.Count = 1;
                    //if ((SW.ChkReverseData("This Category", "Tbl_FinishedGoodType", "EntryNo", Convert.ToString(FlxGrdFinished[CurrentRow, 2]), "", "", " customer Enqiury")) == false)
                    //{
                    //    return;
                    //}
                    //if (SW.ChkReverseData("This Category", "Tbl_EnquiryDt ", "Category", Convert.ToString(FlxGrdFinished[CurrentRow, 2]), "", "", "customer Enqiury"))
                    //{

                        DataTable dt1 = new DataTable();
                        dt1 = BL.FinishedGoodCategory("", "", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "Type");
                        if (dt1.Rows.Count > 0)
                        {
                            TxtCategory.Text = dt1.Rows[0]["Category"].ToString();
                            TxtShortName.Text = dt1.Rows[0]["ShortName"].ToString();
                            TxtEntryNo.Text = dt1.Rows[0]["EntryNo"].ToString();
                            TxtBussinessVertical.Text = dt1.Rows[0]["BussinessVertical"].ToString();
                            TxtsubGroup.Text = dt1.Rows[0]["SubGroupCode"].ToString();
                            for (int i = 0; i < dt1.Rows.Count; i++)
                            {
                                FlexGrdCategory.Rows.Add();
                                FlexGrdCategory[i + 1, 1] = dt1.Rows[i]["TypeOfCategory"].ToString();
                            }
                            SW.SWRowHeaderNocomp(FlexGrdCategory);
                        }
                        DataTable dtSpec = new DataTable();
                        dtSpec = BL.FinishedGoodCategory("", "", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "Specification");
                        if (dtSpec.Rows.Count > 0)
                        {
                            for (int i = 0; i < dtSpec.Rows.Count; i++)
                            {
                                FlexGrdSpecification.Rows.Add();
                                FlexGrdSpecification[i + 1, 1] = dtSpec.Rows[i]["Specification"].ToString();
                                FlexGrdSpecification[i + 1, 2] = dtSpec.Rows[i]["OrderNo"].ToString();
                            }
                            SW.SWRowHeaderNocomp(FlexGrdSpecification);
                        }
                        DataTable dtOper = new DataTable();
                        dtOper = BL.FinishedGoodCategory("", "", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "Operation");
                        C1FlexOperation.Rows.Count = 1;
                        if (dtOper.Rows.Count > 0)
                        {
                            for (int i = 0; i < dtOper.Rows.Count; i++)
                            {
                                C1FlexOperation.Rows.Add();
                                C1FlexOperation[i + 1, 1] = dtOper.Rows[i]["OperationCode"].ToString();
                                
                            }
                            SW.SWRowHeaderNocomp(C1FlexOperation);
                        }


                    //    DataTable dtChemical = new DataTable();
                    //    dtChemical = BL.FinishedGoodCategory("", "", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "SelectChemical");
                    //    if (dtChemical.Rows.Count > 0)
                    //    {
                    //        for (int i = 0; i < dtChemical.Rows.Count; i++)
                    //        {
                    //            FlexChemical.Rows.Add();
                    //            FlexChemical[i + 1, 1] = dtChemical.Rows[i]["Elements"].ToString();
                    //            FlexChemical[i + 1, 2] = dtChemical.Rows[i]["Min"].ToString();
                    //            FlexChemical[i + 1, 3] = dtChemical.Rows[i]["Max"].ToString();
                    //        }
                    //    }
                        SW.SWRowHeaderNocomp(FlexGrdSpecification);
                        SW.SWRowHeaderNocomp(FlexGrdCategory);
                    //    SW.SWRowHeaderNocomp(FlexChemical);
                        tabControl1.SelectedTab = Add;
                    }
                
                else if (FlxGrdFinished.ColSel == 5)
                {

                    //if ((SW.ChkReverseData("This Category", "Tbl_FinishedGoodType", "EntryNo", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "", "", " customer Enqiury")) == false)
                    //{
                    //    return;
                    //}

                    //if (SW.ChkReverseData("This Category", "Tbl_EnquiryDt ", "Category", Convert.ToString(FlxGrdFinished[CurrentRow, 2]), "", "", "customer Enqiury"))
                    //{
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SetFunctionalrights("Marketing", "Category");
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.FinishedGoodCategory("", "", Convert.ToString(FlxGrdFinished[CurrentRow, 1]), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                            FlxGrdFinished.Col = 1;

                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }

                        //}
                        FillGrid();
                        FlxGrdFinished.Col = 1;
                    }
                }
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (FlxGrdFinished.Rows.Count > 1)
                {
                    FlxGrdFinished.Rows.Count = 1;
                    TxtEdCat.Clear();
                    FillGrid();
                }
                else
                {
                    FillGrid();
                }


            }      
                }
          private void TxtEdCat_TextChanged(object sender, EventArgs e)
        {
            int selectedRow = FlxGrdFinished.Row;
            if (TxtEdEntry.Text != "")
                {

                    FlxGrdFinished.Rows.Count = 1;
                    DataTable dt2 = new DataTable();
                    dt2 = BL.FinishedGoodCategory("", "", TxtEdEntry.Text, "Type");
                    
                    if (dt2.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt2.Rows.Count; i++)
                        {
                            FlxGrdFinished.Rows.Add();

                            FlxGrdFinished[i + 1, 1] = dt2.Rows[i]["EntryNo"].ToString();
                            FlxGrdFinished[i + 1, 2] = dt2.Rows[i]["Category"].ToString();
                            FlxGrdFinished[i + 1, 3] = dt2.Rows[i]["ShortName"].ToString();

                        }   
                    }
                }
            }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void FlexGrdCategory_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdCategory.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdCategory);
                    SW.SWRowHeaderNocomp(FlexGrdCategory);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdCategory);
                SW.SWRowHeaderNocomp(FlexGrdCategory);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdCategory, FlexGrdCategory.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexGrdCategory);
        }

        private void FlexGrdCategory_Click(object sender, EventArgs e)
        {
            LblRowInsert.Visible = true;
            lblrow.Visible = false;  
        }

        
        private void LblMandatory_Click(object sender, EventArgs e)
        {

        }

        private void c1FlexGrid1_Click(object sender, EventArgs e)
        {
            LblRowInsert.Visible = true;
            lblrow.Visible = false;  
        }

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdSpecification);
                    SW.SWRowHeaderNocomp(FlexGrdSpecification);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdSpecification);
                SW.SWRowHeaderNocomp(FlexGrdSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdSpecification, FlexGrdSpecification.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexGrdSpecification);
        }

        private void FlexChemical_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (FlexChemical.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(FlexChemical);
            //        SW.SWRowHeaderNocomp(FlexChemical);
            //    }
            //}
            //if (e.KeyCode == Keys.Delete)
            //{
            //    int Row = FlexChemical.RowSel;
            //    int Col = FlexChemical.ColSel;

            //    FlexChemical.Clear(ClearFlags.Content, Row, Col);
            //}

            //else if (e.KeyCode == Keys.F3)
            //{
            //    SW.C1RowInsert(FlexChemical);
            //    SW.SWRowHeaderNocomp(FlexChemical);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(FlexChemical, FlexChemical.Cols.Count, 13);
            //}
            //SW.SWRowHeaderNocomp(FlexChemical);
        }

        private void TxtBussinessVertical_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                //if (StrAction == "Save" || StrAction == "Update")
                //{
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                    FrmV.ShowDialog(this);
              //  }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBussinessVertical_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBussinessVertical_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ( e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtsubGroup_DoubleClick(object sender, EventArgs e)
        {
            
                Callsearch("Group");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                FrmV.ShowDialog(this);
            
        }

        private void TxtsubGroup_KeyDown(object sender, KeyEventArgs e)
        {
             if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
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

        private void TxtsubGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                    FrmV.ShowDialog(this);
                }
            
            e.Handled = true;
        }

        private void C1FlexOperation_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Operation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
            FrmV.ShowDialog(this);
        }

        private void C1FlexOperation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
           

                if ((int)e.KeyCode == keyCode)
                {
                    if (C1FlexOperation.ColSel == 1)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                        FrmV.ShowDialog(this);
                    }
                }
           
            if (e.KeyCode == Keys.F2)
            {
                if (C1FlexOperation.Rows.Count > 1)
                {
                    SW.C1RowDelete(C1FlexOperation);
                    SW.SWRowHeaderNocomp(C1FlexOperation);
                }
            }
           
            if (e.KeyCode == Keys.Delete)
            {
                int Row = C1FlexOperation.RowSel;
                int Col = C1FlexOperation.ColSel;

                C1FlexOperation.Clear(ClearFlags.Content, Row, Col);

            }
           

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(C1FlexOperation);
                SW.SWRowHeaderNocomp(C1FlexOperation);
            }
            if (e.KeyCode == Keys.Enter)
            {
               
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(C1FlexOperation, C1FlexOperation.Cols.Count, 13);
            }
        
        }

        private void C1FlexOperation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Operation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                FrmV.ShowDialog(this);
            }

            e.Handled = true;
        }

        private void TxtCategory_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Category");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
            FrmV.ShowDialog(this);
        }

        private void TxtCategory_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Category");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Category");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinishedGoodCategory");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }
     }
 }
    

