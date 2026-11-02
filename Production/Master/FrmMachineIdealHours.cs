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
    public partial class FrmMachineIdealHours : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String StrAction,FlagType;
        Blayer BL = new Blayer();
        int IncNo;
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        
        DataRow DRow,DRow1, DRow2;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        public FrmMachineIdealHours()
        {
            InitializeComponent();
        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("LocationCode Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtLocationCode.Focus();
                    return;
                }
                
                //if(CmbShift.Text == "")
                //{
                //    MessageBox.Show("Shift Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                //    TxtItemCode.Focus();
                //    return;
                //}
                //if(TxtDate.Text == "")
                //{
                //    MessageBox.Show("Batch Date Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                //    TxtItemCode.Focus();
                //    return;
                //}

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

        public void CallSearch(String _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("MachineHourCallsearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                    break;

                case "Item":
                    SW.SWComSearch("MachineHourCallsearch", "Item", "Item", "", "", "", "", "", "", "", "", "");
                    break;

                case "Shift":
                    SW.SWComSearch("MachineHourCallsearch", "Shift", "Shift", "", "", "", "", "", "", "", "", "");
                    break;
                case "Machine":
                    SW.SWComSearch("MachineHourCallsearch", "Machine", "Machine", "", "", "", "", "", "", "", "", "");
                    break;
                case "Reason":
                    SW.SWComSearch("MachineHourCallsearch", "Reason", "Reason", "", "", "", "", "", "", "", "", "");
                    break;

                case "BatchEd":
                    SW.SWComSearch("MachineHourCallsearch", "BatchEd", "BatchEd", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }


        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {

                        TxtAccYear.Text = MdlAuto.StrAccYearNew;
                        string result = TxtAccYear.Text.Substring(2, 3);
                        string result1 = TxtAccYear.Text.Substring(7, 2);
                        IncNo = SW.SWGetMaxCode("Tbl_MachineIdealHt", "IncNo", "", "AccYear", TxtAccYear.Text, "");
                        TxtBatchNo.Text = "M" + Convert.ToString(string.Format("{0:D5}", IncNo));
                        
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
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text= FrmViewNew.ListSubVar;
                        CodeGen();
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Shift":
                        TxtShift.Text = FrmViewNew.listvar;
                        break;

                    case "BatchEd":
                        TxtEdBatchNo.Text = FrmViewNew.listvar;
                       
                        break;
                    case "Machine":
                       int RowCount = GrdJobcard.RowCount;
                        if ((GrdJobcard.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdJobcard, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdJobcard.RowCount;
                                // single machine only allowed  next verion change 
                                // GrdPrd.Rows.Add();
                                GrdJobcard.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdJobcard.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdJobcard.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdJobcard.CurrentCell = GrdJobcard.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Machine Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdJobcard, FrmViewNew.listvar, 0))
                            {
                                GrdJobcard.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdJobcard.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdJobcard.CurrentRow.Cells[2].Selected = true;
                                GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Machine Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Reason":
                        if (SW.SWGridCheckReapted(GrdReason, FrmViewNew.listvar, 0))
                        {
                            GrdReason.Rows.Add();
                            RowCount = GrdReason.RowCount;
                            GrdReason.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdReason.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdReason.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdReason.CurrentCell = GrdReason.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {
            CodeGen();
            string com = TxtLocationCode.Text + TxtBatchNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DataTable DtData = new DataTable();
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineName", typeof(string)));
            DtData.Columns.Add(new DataColumn("IdealHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("RowNo", typeof(int)));

            for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["MachineCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                DRow["MachineName"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                DRow["IdealHours"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[2].Value);
                DRow["SINO"] = Convert.ToInt16(i + 1);
                DRow["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DataTable DtInsert = new DataTable();
            DtInsert.Rows.Clear();
            DtInsert = BL.MachineIdealGeneration(TxtLocationCode.Text, Convert.ToString(com), TxtAccYear.Text,
                comboBox1.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), Convert.ToDateTime(DTP1.Text).ToString(), FlagType, IncNo, DtAllocate, DtAllocate1);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            SW.SWCntrlsClear(this);
            DtData.Clear();
            DtData1.Clear();
            GrdJobcard.Rows.Clear();
            GrdReason.Rows.Clear();
            FlxGrdBatchNo.Rows.Count = 1;
            FlxGrdBatchNo.Rows.Count = 2;
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void CmbShift_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void CmbShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                //SW.SetFunctionalrights("Marketing", "Category");
                DtInsert.Rows.Clear();
                SW.SWCntrlsClear(this);
                //FlxGrdBatchNo.Rows.Count = 1;
                //FlxGrdBatchNo.Rows.Count = 2;
                BtnSubmit.Text = "&Submit";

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
           // FlxGrdBatchNo.Rows.Count = 1;

            DataTable dt1 = new DataTable();
            dt1 = BL.MachineIdealGenerationdt("", "", "", "Fill");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
            }
            else
            {
                FlxGrdBatchNo.DataSource = dt1;
                FlxGrdBatchNo.Refresh();
            }
                /*for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxGrdBatchNo.Rows.Add();
                    FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                    FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                    FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);*/
            
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (FlxGrdBatchNo.Rows.Count > 1)
                {
                    //FlxGrdBatchNo.Rows.Count = 1;
                    TxtEdBatchNo.Clear();
                   
                    FillGrid();
                }
                else
                {
                    FillGrid();
                }


            }      
        }

        private void Btnget_Click(object sender, EventArgs e)
        {
           // FlxGrdBatchNo.Rows.Count = 1;

            DataTable dt1 = new DataTable();
            dt1 = BL.MachineIdealGenerationdt("", TxtEdBatchNo.Text, "", "Get");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
               /* for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxGrdBatchNo.Rows.Add();
                    FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                    FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                    FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                }*/
               
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            //FlxGrdBatchNo.Rows.Count = 1;

            DataTable dt1 = new DataTable();
            dt1 = BL.MachineIdealGenerationdt("", "", "", "ShowAll");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
            }
            else
            {
                FlxGrdBatchNo.DataSource = dt1;
                FlxGrdBatchNo.Refresh();
            }

                /*for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxGrdBatchNo.Rows.Add();
                    FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                    FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                    FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);*/
            
        }


        public void DisplayHeaderTable(String BatchNo)
        {
              
                    DataTable dt = new DataTable();

                    dt = BL.MachineIdealGenerationdt("", BatchNo, "", "Select");
                    
                    if (dt.Rows.Count > 0)
                    {
                        TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                       // TxtBatchNo.Text = dt.Rows[0]["EntryNo"].ToString();
                        TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                        comboBox1.Text = dt.Rows[0]["Shift"].ToString();
                        DTP1.Text = (Convert.ToDateTime(dt.Rows[0]["MachineDate"]).ToString("dd/MM/yyyy"));
                  
                        
                    }
         }

        public void DisplayDtTable(String BatchNo)
        {
            try
            {
                
                DataTable dt = new DataTable();
                dt = BL.MachineIdealGenerationdt("", BatchNo, "", "Selectdt");
                if (dt.Rows.Count > 0)
                {
                    GrdJobcard.Rows.Clear();
                    int i = 0;
                    while (i < dt.Rows.Count)
                    {
                        // GrdPrd.Rows.Add();
                        GrdJobcard.Rows[i].Cells[0].Value = dt.Rows[i]["MachineCode"].ToString();
                        GrdJobcard.Rows[i].Cells[1].Value = dt.Rows[i]["MachineName"].ToString();
                        GrdJobcard.Rows[i].Cells[2].Value = dt.Rows[i]["IdealHours"].ToString();
                        
                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInnerTable(String BatchNo)
        {
            try
            {
                DtData1 = BL.MachineIdealGenerationdt("", BatchNo, "", "SelectInner");
                 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FlxGrdBatchNo_MouseClick(object sender, MouseEventArgs e)
        {
              if (FlxGrdBatchNo.MouseRow > 0)
                {
                    int selectedRow = FlxGrdBatchNo.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxGrdBatchNo[selectedRow, 1]) != "")
                        {
                            if (FlxGrdBatchNo.ColSel == 4)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                                //string[] sps;
                                //sps = sp.Split("/".ToCharArray());
                                string[] no = sp.Split('/');
                                TxtBatchNo.Text = no[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                      
                                TxtAccYear.Text = no[1];
                                TxtBatchNo.Enabled = false;
                                TxtAccYear.Enabled = false;
                               
                                    DisplayHeaderTable(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                                    DisplayDtTable(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                                    DisplayInnerTable(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                                    tabControl1.SelectedTab = Add;
                                    SW.SWRowHeaderNocomp(FlxGrdBatchNo);
                                
                            }

                            else if (FlxGrdBatchNo.ColSel == 5)
                            {
                             
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.MachineIdealGenerationdt("", Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "Delete");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        FlxGrdBatchNo.Col = 1;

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
                                    }
                                
                                FillGrid();
                                FlxGrdBatchNo.Col = 1;
                            }
                        }
                    }

            }

        }

        private void TxtEdBatchNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("BatchEd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEdBatchNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("BatchEd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void TxtEdBatchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     CallSearch("BatchEd");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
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

        private void CmbShift_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbShift.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectShiftMaster("", "Fill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbShift.Items.Add(StrGradeName);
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

        private void FrmBatchNo_Load(object sender, EventArgs e)
        {
            TxtBatchNo.Enabled = false;
            TxtAccYear.Enabled = false;
            SW.SWCntrlsClear(this);

                 DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IdealHours", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                CodeGen();
        }

     

        private void GrdJobcard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    CallSearch("Machine"); 
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                
                int keyCode = (int)Keys.F1;
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        CallSearch("Machine"); 
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    }
                }


                SW.SWRowHeaderNo(GrdJobcard);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {


            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                    {
                        CallSearch("Machine"); 
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
          
        }

        private void TxtShift_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("Shift");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
            FrmV.Show(this);
        }

        private void TxtShift_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        CallSearch("Shift");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    }
                }


                SW.SWRowHeaderNo(GrdJobcard);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtShift_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {

                    CallSearch("Shift");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
          
        }
        private void FillReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (
                                (DtData1.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                            {
                                GrdReason.Rows.Add();
                                GrdReason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdReason.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdReason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IdealHours"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace stracce = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = stracce.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdJobcard_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJobcard.CurrentCell.ColumnIndex == 3)
            {
               
                Txtmachine.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                TxtIdle.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[2].Value);
                GrpIdle.Visible = true;
                GrpIdle.BringToFront(); 
                if (DtData1.Rows.Count >= 1)
                {
                    FillReasonGrid(DtData1, "DtData1");
                }
            }
        }

        private void BtnOkIdle_Click(object sender, EventArgs e)
        {
            String totidletime = "";
            try
            {

                DateTime IdelTime, counttime;
                counttime = Convert.ToDateTime(GrdReason.Rows[0].Cells[2].Value);
                GrdJobcard.CurrentRow.Cells[2].Value = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[2].Value).ToString("HH:mm:ss");

                IdelTime = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[2].Value);

                DataTable DtDatidle = new DataTable();
                DataRow DRow = null;
                DtDatidle.Columns.Add(new DataColumn("Timess", typeof(string)));



                for (int i = 0; i < GrdReason.Rows.Count - 1; i++)
                {


                    if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                        GrdReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                        counttime = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value);

                    }
                    DRow = DtDatidle.NewRow();
                    DRow["Timess"] = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                    DtDatidle.Rows.Add(DRow);




                }
                DataTable dt = new DataTable();
                dt = BL.PrdEntryIdleSelect(DtDatidle);
                if (dt.Rows.Count > 0)
                {

                    totidletime = Convert.ToDateTime(dt.Rows[0]["timess"]).ToString("HH:mm:ss");

                }


                if (Convert.ToDateTime(IdelTime).ToString("HH:mm:ss") == totidletime.ToString())
                {
                    DataTable_Reason();
                    GrpIdle.Visible = false;
                    GrpIdle.SendToBack();
                    GrdJobcard.Visible = true;
                    
                }
                else
                {
                    MessageBox.Show("Check the Idle Hours::" + Convert.ToDateTime(IdelTime).ToString("HH:mm:ss"), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdReason.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void ReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtBatchNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);

                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == VntSchNo & 
                            (DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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
        public void DataTable_Reason()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtBatchNo.Text + "/" + TxtAccYear.Text;
                ReasonDataDel(DtData1);

                for (int i = 0; i < GrdReason.RowCount - 1; i++)
                {
                    DRow2 = DtData1.NewRow();
                    DRow2["EntryNo"] = Convert.ToString(com);
                    DRow2["MachineCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow2["ReasonCode"] = Convert.ToString(GrdReason.Rows[i].Cells[0].Value);
                    DRow2["ReasonName"] = Convert.ToString(GrdReason.Rows[i].Cells[1].Value);
                    DRow2["IdealHours"] = Convert.ToString(GrdReason.Rows[i].Cells[2].Value);
                    DRow2["SINO"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(GrdReason.CurrentCell.RowIndex + 1);
                    DtData1.Rows.Add(DRow2);
                    DtAllocate1 = DtData1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelIdle_Click(object sender, EventArgs e)
        {
            GrpIdle.Visible = false;
            GrpIdle.SendToBack();
            GrdReason.Rows.Clear();
            GrdJobcard.Visible = true;
        }

        private void GrdReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReason.CurrentCell.ColumnIndex == 0)
                {
                    CallSearch("Reason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 

        }

        private void GrdReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (GrdReason.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        CallSearch("Reason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    }
                }


                SW.SWRowHeaderNo(GrdReason);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdReason.CurrentCell.ColumnIndex == 0)
                    {
                        CallSearch("Reason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmMachineHours");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
          
        }

        private void comboBox1_Enter(object sender, EventArgs e)
        {

            try
            {
                String StrGradeName = "";
                comboBox1.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectShiftMaster("", "Fill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            comboBox1.Items.Add(StrGradeName);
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

    }
}
