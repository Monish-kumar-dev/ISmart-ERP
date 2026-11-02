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
    public partial class FrmBatchNo : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String StrAction,FlagType;
        Blayer BL = new Blayer();
        int IncNo;
        DataTable DtInsert = new DataTable();
        public FrmBatchNo()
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
                if(TxtItemCode.Text == "")
                {
                    MessageBox.Show("ItemCode Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtItemCode.Focus();
                    return;
                }
                if(CmbShift.Text == "")
                {
                    MessageBox.Show("Shift Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtItemCode.Focus();
                    return;
                }
                if(TxtDate.Text == "")
                {
                    MessageBox.Show("Batch Date Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtItemCode.Focus();
                    return;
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

        public void CallSearch(String _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                     SW.SWComSearch("BatchNotCallsearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                    break;

                case "Item":
                    SW.SWComSearch("BatchNotCallsearch", "Item", "Item", "", "", "", "", "", "", "", "", "");
                    break;

                case "Shift":
                    SW.SWComSearch("BatchNotCallsearch", "Shift", "Shift", "", "", "", "", "", "", "", "", "");
                    break;

                case "BatchEd":
                    SW.SWComSearch("BatchNotCallsearch", "BatchEd", "BatchEd", "", "", "", "", "", "", "", "", "");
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
                        IncNo = SW.SWGetMaxCode("Tbl_BatchNo", "IncNo", "", "AccYear", TxtAccYear.Text, "");
                        TxtBatchNo.Text = "TEK" + Convert.ToString(string.Format("{0:D5}", IncNo)) + "/" + result + result1;
                        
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
                        CmbShift.Text = FrmViewNew.listvar;
                        break;

                    case "BatchEd":
                        TxtEdBatchNo.Text = FrmViewNew.listvar;
                       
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
            DataTable DtInsert = new DataTable();
            DtInsert.Rows.Clear();
            DtInsert = BL.BatchNoGeneration(TxtLocationCode.Text,TxtBatchNo.Text , TxtAccYear.Text, TxtItemCode.Text, TxtItemName.Text, CmbShift.Text, TxtQuantity.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), Convert.ToDateTime(TxtDate.Text).ToString(), FlagType, IncNo);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            SW.SWCntrlsClear(this);
            FlxGrdBatchNo.Rows.Count = 1;
            FlxGrdBatchNo.Rows.Count = 2;
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                SW.SetFunctionalrights("Marketing", "Category");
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
            dt1 = BL.BatchNoGeneration("", "", "", "Fill");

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
            dt1 = BL.BatchNoGeneration("", TxtEdBatchNo.Text, "", "Get");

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
            dt1 = BL.BatchNoGeneration("", "", "", "ShowAll");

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

                    dt = BL.BatchNoGeneration("",BatchNo, "", "Select");
                    
                    if (dt.Rows.Count > 0)
                    {
                        TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        TxtBatchNo.Text = dt.Rows[0]["BatchNo"].ToString();
                        TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                        TxtItemCode.Text = dt.Rows[0]["ItemCode"].ToString();
                        TxtItemName.Text = dt.Rows[0]["ItemName"].ToString();
                        CmbShift.Text = dt.Rows[0]["Shift"].ToString();
                        TxtDate.Text = (Convert.ToDateTime(dt.Rows[0]["BatchDate"]).ToString("dd/MM/yyyy"));
                        TxtQuantity.Text = dt.Rows[0]["Quantity"].ToString();
                        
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
                                //string sp = (Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                                //string[] sps;
                                //sps = sp.Split("/".ToCharArray());
                                //TxtBatchNo.Text = sps[1];
                               
                                //TxtAccYear.Text = sps[2];
                                TxtBatchNo.Enabled = false;
                                TxtAccYear.Enabled = false;
                                if (SW.ChkReverseData("This BatchNo", "Tbl_PrdEntJob ", "LotNo", Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "", "Production Entry"))
                                {
                                    DisplayHeaderTable(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));

                                    tabControl1.SelectedTab = Add;
                                    SW.SWRowHeaderNocomp(FlxGrdBatchNo);
                                }
                            }

                            else if (FlxGrdBatchNo.ColSel == 5)
                            {
                                if (SW.ChkReverseData("This BatchNo", "Tbl_PrdEntJob ", "LotNo", Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "", "Production Entry"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.BatchNoGeneration("", Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "Delete");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmBatchNo");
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
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtDate);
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

    }
}
