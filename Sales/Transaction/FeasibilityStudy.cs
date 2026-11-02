using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FeasibilityStudy : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FeasibilityStudy()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        //Code Generation for Feasiable No
        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_FeasStudyHD", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtFesNo.Text = TmpInc + "/" + MdlAuto.StrAccYear;
            TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TmpInc;
        }
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtFesNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("FeasiableNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Parameter", typeof(string)));
            DtData.Columns.Add(new DataColumn("Ourreq", typeof(string)));
            DtData.Columns.Add(new DataColumn("Feasiability", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
            for (int i = 0; i < GrdFes.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                GrdFes[i + 1, 4] = Convert.ToString(com);


                DRow["FeasiableNo"] = GrdFes[i + 1, 4];
                DRow["Parameter"] = Convert.ToString(GrdFes[i + 1, 1]);
                DRow["Ourreq"] = Convert.ToString(GrdFes[i + 1, 2]);
                DRow["Feasiability"] = Convert.ToString(GrdFes[i + 1, 3]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = Convert.ToString(GrdFes[i + 1, 5]);
                DRow["EntryDatetime"] = SW.SWDateNow();
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String Recommantation = null;
            if (RdBtnFes.Checked == true)
            {
                Recommantation = RdBtnFes.Text;
            }
            else
            {
                Recommantation = RdBtnNotFes.Text;
            }

            DtInsert = BL.Feasiable(com.ToString(), TxtFesDate.Text, TxtIncMat.Text, TxtAccYear.Text,
            TxtEnqNo.Text, TxtEnqDate.Text, TxtCustCode.Text,  TxtPartCode.Text,
            Recommantation.ToString(), TxtRemarks.Text, TxtAppBy.Text, Type, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdFes.Rows.Count=1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                GrdFes.Rows.Count = 2;
                TxtEnqNo.Focus();
            }

            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Filter1":
                        TxtSFeasNo.Text = FrmViewNew.listvar;
                        break;

                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        break;

                    case "Enquiry":
                        TxtEnqNo.Text = FrmViewNew.listvar;
                        TxtEnqDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        TxtCustCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = FrmViewNew.ListSubVar2;
                        TxtPartCode.Text = FrmViewNew.ListSubVar3;
                        TxtPartName.Text = FrmViewNew.ListSubVar4;
                        GrdFes.Focus();
                        break;

                    case "Employee":
                        TxtAppBy.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Autocomplete()
        {
          
            DataTable dt = new DataTable();
            dt = BL.SelectFeasiable("AutoComplete", "", MdlAuto.StrAccYear, "", "", "", "", "");
            SW.SWSetAutoCompleteTextBox(textBox1, dt);
          
        }
        public void DisplayHeaderTable(String FeasiableNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectFeasiable("SelectHd",FeasiableNo,MdlAuto.StrAccYear,"","","","","");
                if (dt.Rows.Count > 0)
                {
                    TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
                    TxtFesNo.Text = dt.Rows[0]["FeasiableNo"].ToString();
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["FeasiableDate"]) == "")
                    {
                        TxtFesDate.Text = "";
                    }
                    else
                    {
                        TxtFesDate.Text = (Convert.ToDateTime(dt.Rows[0]["FeasiableDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtEnqNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EnquiryDate"]) == "")
                    {
                        TxtEnqDate.Text = "";
                    }
                    else
                    {
                        TxtEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    TxtPartCode.Text = dt.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHD", "ItemCode", dt.Rows[0]["PartNo"].ToString());
                    if (Convert.ToString(dt.Rows[0]["Recommendation"]) == "Feasible")
                    {
                        RdBtnFes.Checked = true;
                    }
                    else
                    {
                        RdBtnNotFes.Checked = true;
                    }
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    TxtAppBy.Text = dt.Rows[0]["ApprovalBy"].ToString();
                    //TxtReviNo.Text = dt.Rows[0]["RevisionNo"].ToString();
                    //if (Convert.ToString(dt.Rows[0]["RevisionDate"]) == "")
                    //{
                    //    TxtReviDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtReviDate.Text = (Convert.ToDateTime(dt.Rows[0]["RevisionDate"]).ToString("dd/MM/yyyy"));
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String FeasiableNo)
        {
            try
            {
                DataTable dt = new DataTable();
                GrdFes.Rows.Count = 1;
                dt = BL.SelectFeasiable("SelectDt", FeasiableNo,MdlAuto.StrAccYear,"","","","","");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdFes.Rows.Add();
                        GrdFes[i + 1, 1] = dt.Rows[i]["Parameter"].ToString();
                        GrdFes[i + 1, 2] = dt.Rows[i]["Ourreq"].ToString();
                        GrdFes[i + 1, 3] = dt.Rows[i]["Feasiability"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdFes);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFesDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFesDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_Enter(object sender, EventArgs e)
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

        private void TxtEnqNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Enquiry");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            try
            {
                label5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtAppBy, label5, 1);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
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
        }

        private void TxtEnqDate_Leave(object sender, EventArgs e)
        {
            if (TxtEnqDate.Text != "")
            {
                if (TxtEnqDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEnqDate.Text);
                    TxtEnqDate.Clear();
                    TxtEnqDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtFesDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Feasibility Date") == false)
                    {
                        TxtEnqDate.Text = "";
                        TxtEnqDate.Focus();
                    }
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFesDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtEnqDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void GrdFes_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdFes.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdFes);
                    SW.SWRowHeaderNocomp(GrdFes);
                }
            }
            if (GrdFes.ColSel == 3)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = GrdFes.RowSel;
                    int Col = GrdFes.ColSel;
                    GrdFes.Clear(ClearFlags.Content, Row, Col);
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdFes);
                SW.SWRowHeaderNocomp(GrdFes);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdFes, GrdFes.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdFes);
            }
        }
      
        private void FillGrid(string Event)
        {
            FlexEditFeasible.Rows.Count = 1;
            if (Event == "FillGrid")
            {
                dt = BL.SelectFeasiable("FillGrid","", MdlAuto.StrAccYear, "", "", "", "", "");
            }

            if (Event == "Get")
            {
                dt = BL.SelectFeasiable("Get", TxtSFeasNo.Text, MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "");

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectFeasiable("FillGrid1", TxtSFeasNo.Text, MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }

            FillData(dt, Event);
        }
        private void FillData(DataTable FillDt, String Event)
        {
            try
            {
                FlexEditFeasible.Rows.Count = 1;
                int row = FillDt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexEditFeasible.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            FlexEditFeasible[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                        }
                        FlexEditFeasible[i + 1, 1] = dt.Rows[i]["FeasiableNo"].ToString();
                        FlexEditFeasible[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["FeasiableDate"]).ToString("dd/MM/yyyy");
                        FlexEditFeasible[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                        FlexEditFeasible[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(FlexEditFeasible[i + 1, 3]));
                        FlexEditFeasible[i + 1, 5] = dt.Rows[i]["PartNo"].ToString();
                        FlexEditFeasible[i + 1, 6] = SW.SWGet_Name("ItemName", "Tbl_ItemHD", "ItemCode", Convert.ToString(FlexEditFeasible[i + 1, 5]));
                    }
                }

                if (Event != "FillGrid1")
                {
                    SW.SWRowHeaderNocomp(FlexEditFeasible);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReviDate_Leave(object sender, EventArgs e)
        {
            //if (TxtReviDate.Text != "")
            //{
            //    if (TxtReviDate.Text.Length < 10)
            //    {
            //        SW.IsDate(TxtReviDate.Text);
            //        TxtReviDate.Clear();
            //        TxtReviDate.Focus();
            //    }
            //    else
            //    {
            //        if (SW.EntryDtChkGrt("Revision Date", Convert.ToDateTime(TxtFesDate.Text), Convert.ToDateTime(TxtReviDate.Text), "Feasibility Date") == false)
            //        {
            //            TxtReviDate.Text = "";
            //            TxtReviDate.Focus();
            //        }
            //    }
            //}
        }

        private void TxtReviNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtReviNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FeasibilityStudy_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEnqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtFesDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Feasibility Date") == false)
                    {
                        TxtEnqDate.Text = "";
                        TxtEnqDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtReviDate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Revision Date", Convert.ToDateTime(TxtFesDate.Text), Convert.ToDateTime(TxtReviDate.Text), "Feasibility Date") == false)
                //    {
                //        TxtReviDate.Text = "";
                //        TxtReviDate.Focus();
                //    }
                //}
            }
            catch (Exception ex)
            {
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
                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(GrdFes)))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdFes.Rows.Count=1;
                    SW.SWCntrlsClear(this);
                    TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CodeGen();
                    StrAction = "Save";
                    GrdFes.Rows.Count = 2;
                    FillGrid("FillGrid");
                    TxtEnqNo.Focus();
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "Enquiry":
                    SW.SWComSearch("MarketingCallsearch", "ENQUIRYFEASIBLE", "Enquiry", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;
                case "Employee":
                    SW.SWComSearch("MarketingCallsearch", "EMPLOYEEFEASIBLE", "Employee", "", "", "", "", "", "", "", "", "");
                    break;
                case "Filter1":
                    SW.SWComSearch("MarketingCallsearch", "FEASIBLEFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;
                case "Filter2":
                    SW.SWComSearch("MarketingCallsearch", "FEASIBLEFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSFeasNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;

            }

        }
        private void Emp()
        {
            if (TxtSFeasNo.Text == "Press F1 For Choose")
            {
                TxtSFeasNo.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
        }

        private void WaterMark()
        {
            TxtSFeasNo.ForeColor = Color.LightGray;
            TxtSFeasNo.Text = "Press F1 For Choose";
            this.TxtSFeasNo.Leave += new System.EventHandler(this.TxtSFeasNo_Leave);
            this.TxtSFeasNo.Enter += new System.EventHandler(this.TxtSFeasNo_Enter);

            TxtSCustCode.ForeColor = Color.LightGray;
            TxtSCustCode.Text = "Press F1 For Choose";
            this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
            this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
        }

        private void TxtSFeasNo_Enter(object sender, EventArgs e)
        {
            if (TxtSFeasNo.Text == "Press F1 For Choose")
            {
                TxtSFeasNo.Text = "";
                TxtSFeasNo.ForeColor = Color.Black;
            }
        }

        private void TxtSFeasNo_Leave(object sender, EventArgs e)
        {
            if (TxtSFeasNo.Text.Length == 0)
            {
                TxtSFeasNo.Text = "Press F1 For Choose";
                TxtSFeasNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSFeasNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexEditFeasible.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.ShowDialog(this);
                }
            }     
        }

        private void TxtSFeasNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.ShowDialog(this);
                }

            }

            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSFeasNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
            FrmV.ShowDialog(this);   
        }

        private void TxtSCustCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
                TxtSCustCode.ForeColor = Color.Black;
            }
        }

        private void TxtSCustCode_Leave(object sender, EventArgs e)
        {

            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.ShowDialog(this);
                }
            }

            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSCustCode_KeyUp(object sender, KeyEventArgs e)
        {
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexEditFeasible.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
                    FrmV.ShowDialog(this);
                }
            }     
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FeasiablityStudy");
            FrmV.ShowDialog(this);  
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShow.Focus();
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexEditFeasible.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexEditFeasible.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }

                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectFeasiable("FillGrid","", MdlAuto.StrAccYear, "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }


        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            WaterMark();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            WaterMark();
        }

        private void FeasibilityStudy_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNocomp(GrdFes);
            SW.SWRowHeaderNocomp(FlexEditFeasible);
            TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
            WaterMark();
            TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            Column comboCol = GrdFes.Cols[2];
            Column ComboCol = GrdFes.Cols[3];
            GrdFes.Cols[1].Editor = this.textBox1;
        }

        private void TbCtrlFeasStudy_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlFeasStudy.SelectedTab.Text == "Edit")
                {
                    if (FlexEditFeasible.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        GrdFes.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtEnqNo.Enabled = true;
                        }
                        else
                        {
                            TxtEnqNo.Enabled = false;
                        }

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdFes.Rows.Count = 2;
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtEnqNo.Enabled = true;
                            TxtEnqNo.Focus();
                        }
                        else
                        {
                            TxtEnqNo.Enabled = false;
                        }

                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                    }
                }

                else
                {
                    TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdFes.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdFes.Rows.Count = 2;
                        TxtFesDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtEnqNo.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtEnqNo.Enabled = true;
                        }
                        else
                        {
                            TxtEnqNo.Enabled = false;
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexEditFeasible_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlexEditFeasible.Row;
            if (FlexEditFeasible.MouseRow > 0)
            {
                if (FlexEditFeasible.ColSel == 7)
                {

                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayHeaderTable(Convert.ToString(FlexEditFeasible[CurrentRow, 1]));
                    DisplayDtTable(Convert.ToString(FlexEditFeasible[CurrentRow, 1]));
                    TbCtrlFeasStudy.SelectedTab = Add;
                    TxtCustCode.Focus();

                }
                else if (FlexEditFeasible.ColSel == 8)
                {

                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                      //  FeasibilityStudy_Activated("", e);
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectFeasiable("Delete", Convert.ToString(FlexEditFeasible[CurrentRow, 1]), "", "", "", "", "", "");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            FillGrid("FillGrid1");
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            CmbPageSize.SelectedIndex = 1;
                            CmbPageSize.SelectedIndex = 0;
                            FillGrid("FillGrid1");
                            if (FlexEditFeasible.Rows.Count > 1)
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                            }
                            else
                            {
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = true;

                            }
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        }
                    }
                }
            }
        }

        private void FeasibilityStudy_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
           // TxtReviDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void GrdFes_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdFes.Cols[1].Editor = this.textBox1;
        }

        private void GrdFes_EnterCell(object sender, EventArgs e)
        {
            Autocomplete();
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("FillGrid1");
                }
            }
            else
            {
                MessageBox.Show("PageNumber Should Not be Empty");
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtFrom, e);
        }

        private void TxtTo_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtTo, e);
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy"); 
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {

            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

    }
}
