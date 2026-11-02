using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmRandDSupEnq : Form
    {
        
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction;
        int _intIncNo;
        String ErrorResult;        

        public FrmRandDSupEnq()
        {
            InitializeComponent();
        }

        //Form Load
        private void FrmRandDSupEnq_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdSupEnq);
                SW.SWGridColor(GridSuppEnqPO);
                SW.SWRowHeaderNo(GrdSupEnq);
                SW.SWRowHeaderNo(GridSuppEnqPO);
                SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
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
            GridSuppEnqPO.Rows.Clear();
            DataTable DT = new DataTable();
            DT = BL.SelectSupEnqRnd("FillGrid", "", "", "");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GridSuppEnqPO.Rows.Add();
                    GridSuppEnqPO.Rows[i].Cells[0].Value = DT.Rows[i]["EnqNo"].ToString();
                    GridSuppEnqPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["EnqDate"]).ToString("dd/MM/yyyy");
                    GridSuppEnqPO.Rows[i].Cells[2].Value = DT.Rows[i]["SuppCode"].ToString();
                    GridSuppEnqPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                    GridSuppEnqPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                    GridSuppEnqPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString(); 
                }
            }
        }

        //Form Key Press
        private void FrmRandDSupEnq_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            else if (e.KeyChar == 39)
            {
                e.Handled = true;
            }
            SW.EscapeEvent(this, e);
        }

        //Change Record
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        //Code Generation for Enquiry No
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_RnDSupEnqHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEnqNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        
        //Insert Table
        private void InsertTable(string Type)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtLocationCode.Text + TxtEnqNo.Text + '/' + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EnqNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdSupEnq.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EnqNo"] = Convert.ToString(com);
                DRow["SubGroupCode"] = Convert.ToString(GrdSupEnq.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdSupEnq.Rows[i].Cells[2].Value);
                DRow["Qty"] = Convert.ToDouble(GrdSupEnq.Rows[i].Cells[4].Value);
                DRow["UOM"] = Convert.ToString(GrdSupEnq.Rows[i].Cells[5].Value);
                DRow["Remarks"] = Convert.ToString(GrdSupEnq.Rows[i].Cells[6].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.SupEnqHdinsertRnd(Type, com.ToString(), TxtEnqDate.Text, TxtEnqNo.Text,
            TxtAccYear.Text, TxtSupCode.Text,TxtSupName.Text,
            TxtDueDate.Text, TxtContPer.Text,TxtLocationCode.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            DtAllocate);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdSupEnq.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //TxtboxClear();
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
            }

            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //Delete Table
        private void DeleteTable(string Type)
        {
            try
            {
                string EnqNo = TxtLocationCode.Text + TxtEnqNo.Text + "/" + TxtAccYear.Text;
                BL.SelectSupEnqRnd(Type, EnqNo, "", "");
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        //Call Search
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SupEnq":
                        SW.SWComSearch("select DISTINCT A.EnqNo,A.EnqDate,A.SuppCode,B.PartyName from Tbl_RnDSupEnqHd A,Tbl_VendorHd B where A.SuppCode = B.PartyCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "SupEnq", "EnqNo", "EnqDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "SuppCode", "Supplier Code", "SuppName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                       break;

                    case "Supplier":
                       SW.SWComSearch("select  PartyCode,PartyName from Tbl_VendorHd", "Supplier", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SupEnqGroup":
                        SW.SWComSearch("select A.SubGroupCode,B.SubGroupName,A.ItemCode,C.ItemName,A.UOM from Tbl_SupMat A,Tbl_ItemSubGroup B,Tbl_ItemHd C where A.SubGroupCode = B.SubGroupCode and A.ItemCode = C.ItemCode and A.SupplierCode = '" + TxtSupCode.Text + "' ", "SupEnqGroup", "SubGroupCode", "SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Asc", "ItemCode", "Item Code", "ItemName", "Item Name", "UOM", "UOM", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Show Records
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {                
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SupEnq":
                        TxtSEnqNo.Text = FrmView.listvar;
                        break;

                    case "Supplier":
                        TxtSupCode.Text = FrmView.listvar;
                        TxtSupName.Text = FrmView.ListSubVar;
                        TxtDueDate.Focus();
                        break;

                    case "SupEnqGroup":
                        int RowCount = GrdSupEnq.RowCount;
                        if ((GrdSupEnq.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSupEnq, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {                                
                                RowCount = GrdSupEnq.RowCount;
                                GrdSupEnq.Rows.Add();
                                GrdSupEnq.Rows[RowCount-1].Cells[0].Value = FrmView.listvar;
                                GrdSupEnq.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSupEnq.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupEnq.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdSupEnq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar3;
                                GrdSupEnq.Rows[RowCount - 1].Cells[6].Selected = true;
                                GrdSupEnq.CurrentCell = GrdSupEnq.Rows[RowCount - 1].Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSupEnq, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                //GrdSupEnq.Rows.Add();
                                RowCount = GrdSupEnq.RowCount;
                                GrdSupEnq.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdSupEnq.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdSupEnq.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupEnq.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                GrdSupEnq.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                                GrdSupEnq.CurrentRow.Cells[6].Selected = true;
                                GrdSupEnq.CurrentCell = GrdSupEnq.CurrentRow.Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Material Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtSupCode.Focus();
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Enquiry No Validated
        private void TxtEnqNo_Validated(object sender, EventArgs e)
        {
            if (TxtEnqNo.Text != "" && StrAction == "Save")
            {
                if (SW.ChkRepeatData("Tbl_RnDSupEnqHd", "EnqNo", TxtEnqNo.Text + "/" + TxtAccYear.Text) == false)
                {
                    TxtEnqNo.Text = "";
                    TxtEnqNo.Focus();
                }
            }
        }

        //Enquiry Date Enter For Date Lable Show
        private void TxtEnqDate_Enter(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LblDate.Visible = true;
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
            }
        }

        //Enquiry Date Leave For Date Lable Hide
        private void TxtEnqDate_Leave(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LblDate.Visible = false;
                if (TxtEnqDate.Text != "")
                {
                    if (TxtEnqDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtEnqDate.Text);
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
            }
        }

        //Enquiry Date Key Press
        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtEnqDate);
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

                {
                    e.Handled = true;
                }
            }
        }
       
        //Cann't Change the Supplier Name
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        
        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSupName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmRandDSupEnq_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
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
                if (TxtSupCode.Text == "")
                {
                    MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSupCode.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdSupEnq))
                    {
                        for (int i = 0; i < GrdSupEnq.RowCount - 1; i++)
                        {
                           int Count = 0;
                            for (int j = 0; j < GrdSupEnq.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdSupEnq.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupEnq.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupEnq.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupEnq.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdSupEnq.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdSupEnq.Focus();
                                        GrdSupEnq.Rows[i].Cells[0].Selected = true;
                                        GrdSupEnq.CurrentCell = GrdSupEnq.Rows[i].Cells[0];
                                        return;
                                    }

                                }
                            }
                        }
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSupEnq.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS3, LblHelp1, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;

        }

        private void TxtDueDate_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    SW.VisibleF1Hlp(DTP2, LblDate, 0);
                    LblDate.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDueDate_Leave(object sender, EventArgs e)
        {
            LblDate.Visible = false;

            if (TxtDueDate.Text.Length < 10)
            {
                SW.IsDate(TxtDueDate.Text);
                TxtDueDate.Clear();
                TxtDueDate.Focus();
            }
            else if (TxtDueDate.Text != "")
            {
                if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Enquiry Date") == false)
                {
                    TxtDueDate.Text = "";
                    TxtDueDate.Focus();
                }
            }
            
        }

        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtDueDate);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtEnqDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtDueDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDueDate.Text != "")
                {
                //    if (SW.EntryDtChkGrt("Due Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Enquiry Date") == false)
                //    {
                //        TxtDueDate.Text = "";
                //        TxtDueDate.Focus();
                //    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupEnq_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupEnq.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                //LblRowIns.Visible = true;
                if (GrdSupEnq.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (Convert.ToString(GrdSupEnq.CurrentRow.Cells[0].Value) == "")
                {
                    GrdSupEnq.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdSupEnq.CurrentRow.Cells[4].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupEnq_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                    if (GrdSupEnq.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp2.Visible = false;
                    }
                    LblInsRow.Visible = false;
                
               
                    if (GrdSupEnq.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }

                    else
                    {
                        LblDelRow.Visible = false;
                    }
                
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupEnq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSupEnq);
        }

        private void GrdSupEnq_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupEnq.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("SupEnqGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                    FrmV.Show(this);
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupEnq_KeyDown(object sender, KeyEventArgs e)
        {
             try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupEnq, 0, 13);
                }
               
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (GrdSupEnq.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("SupEnqGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                            FrmV.Show(this);
                        }

                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (GrdSupEnq.RowCount > 1)
                        {
                            SW.STRowDelete(GrdSupEnq);
                        }
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdSupEnq.Rows.Insert(GrdSupEnq.CurrentRow.Index, DataGrid);
                    }
                SW.SWRowHeaderNo(GrdSupEnq);
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TbCtrlSupEnq_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSupEnq.SelectedTab.Text == "Edit")
                {
                    GrdSupEnq.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSupEnq.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnqNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SupEnq");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnqNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEnqNo.Text != "")
                {
                    GridSuppEnqPO.Rows.Clear();
                    DataTable DT = new DataTable();
                    DT = BL.SelectSupEnqRnd("SelectHd", TxtSEnqNo.Text, "", "");
                    int row = DT.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GridSuppEnqPO.Rows.Add();
                            GridSuppEnqPO.Rows[i].Cells[0].Value = DT.Rows[i]["EnqNo"].ToString();
                            GridSuppEnqPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["EnqDate"]).ToString("dd/MM/yyyy");
                            GridSuppEnqPO.Rows[i].Cells[2].Value = DT.Rows[i]["SuppCode"].ToString();
                            GridSuppEnqPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                            GridSuppEnqPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                            GridSuppEnqPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString(); 
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(string EnqNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectSupEnqRnd("SelectDt",EnqNo,"","");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSupEnq.Rows.Add();
                       
                        GrdSupEnq.Rows[i].Cells[0].Value = dt.Rows[i]["SubGroupCode"].ToString();
                        GrdSupEnq.Rows[i].Cells[1].Value = dt.Rows[i]["SubGroupName"].ToString();
                        GrdSupEnq.Rows[i].Cells[2].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdSupEnq.Rows[i].Cells[3].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdSupEnq.Rows[i].Cells[4].Value = dt.Rows[i]["Qty"].ToString();
                        GrdSupEnq.Rows[i].Cells[5].Value = dt.Rows[i]["UOM"].ToString();
                        GrdSupEnq.Rows[i].Cells[6].Value = dt.Rows[i]["Remarks"].ToString();                  
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String EnqNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectSupEnqRnd("SelectHd",EnqNo,"","");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(dt.Rows[0]["EnqDate"]) == "")
                    {
                        TxtEnqDate.Text = "";
                    }
                    else
                    {
                        TxtEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnqDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                    {
                        TxtDueDate.Text = "";
                    }
                    else
                    {
                        TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtContPer.Text = dt.Rows[0]["ConPerson"].ToString();               
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSuppEnqPO_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[0].Value) != "")
                {
                    if (GridSuppEnqPO.CurrentCell.ColumnIndex == 6)
                    {
                        FrmRandDSupEnq_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[4].Value);
                        TxtLocationName.Text = Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[5].Value);
                        string sp = (Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEnqNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1];
                        TxtSupCode.Text = Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[2].Value);
                        TxtSupName.Text = Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[3].Value);
                        DisplayHeaderTable(Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[0].Value));
                        SW.SetFunctionalrights("R & D", "Supplier Enquiry");
                        SW.SWFormButtonStatus(this, "Update");
                        TbCtrlSupEnq.SelectedTab = Add;
                        TxtEnqNo.Focus();

                    }
                    else if (GridSuppEnqPO.CurrentCell.ColumnIndex == 7)
                    {
                        FrmRandDSupEnq_Activated("", e);
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectSupEnqRnd("Delete", Convert.ToString(GridSuppEnqPO.CurrentRow.Cells[0].Value), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSEnqNo.Clear();
                                        FillGrid();
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                }
                            }
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSuppEnqPO_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSuppEnqPO);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSuppEnqPO_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSuppEnqPO);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRandDSupEnq_Activated(object sender, EventArgs e)
        {
           
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Enquiry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Enquiry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnqNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnqNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHelp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupEnq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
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

        private void TxtSEnqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SupEnq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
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

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEnqNo.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();
                FillGrid();
                TxtSEnqNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RndSupEnquiry");
                        FrmV.ShowDialog(this);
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(TxtLocationName, LblHelp1, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp1.Visible = false;
                CodeGen();
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSEnqNo.Text == "")
                            {
                                DT = BL.SelectSupEnqRnd("FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSEnqNo.Text != "")
                            {
                                DT = BL.SelectSupEnqRnd("FromDt2", TxtSEnqNo.Text, TxtFrom.Text, TxtTo.Text);
                            }
                            GridSuppEnqPO.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GridSuppEnqPO.Rows.Add();
                                    GridSuppEnqPO.Rows[i].Cells[0].Value = DT.Rows[i]["EnqNo"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["EnqDate"]).ToString("dd/MM/yyyy");
                                    GridSuppEnqPO.Rows[i].Cells[2].Value = DT.Rows[i]["SuppCode"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString(); 
                                }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSEnqNo.Text == "")
                            {
                                DT = BL.SelectSupEnqRnd("FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSEnqNo.Text != "")
                            {
                                DT = BL.SelectSupEnqRnd("FromDt2", TxtSEnqNo.Text, TxtFrom.Text, TxtTo.Text);
                            }
                            GridSuppEnqPO.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GridSuppEnqPO.Rows.Add();
                                    GridSuppEnqPO.Rows[i].Cells[0].Value = DT.Rows[i]["EnqNo"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["EnqDate"]).ToString("dd/MM/yyyy");
                                    GridSuppEnqPO.Rows[i].Cells[2].Value = DT.Rows[i]["SuppCode"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[3].Value = DT.Rows[i]["PartyName"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[4].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GridSuppEnqPO.Rows[i].Cells[5].Value = DT.Rows[i]["LocationName"].ToString();                                  
                                }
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

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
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
