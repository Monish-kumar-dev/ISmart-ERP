using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmARDIncentives : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable SelectDT = new DataTable();
        DataTable LoadDT = new DataTable();
        DataTable PageDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FrmARDIncentives()
        {
            InitializeComponent();
        }

        private void LoadColumnHeader()
        {
            try
            {
                LoadDT = BL.SelectAnnualincentives("", "", "", "SelectARD", "", "", "", "", "",0);
                int rowcount = LoadDT.Rows.Count;
                FlxGrdAnnualIncentive.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                FlxGrdAnnualIncentive.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlxGrdAnnualIncentive.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                //set merging, dragging and freezing permissions
                FlxGrdAnnualIncentive.AllowMerging = AllowMergingEnum.FixedOnly;
                //FlxGrdAnnualIncentive.AllowDragging = AllowDraggingEnum.Both;
                //FlxGrdAnnualIncentive.AllowFreezing = AllowFreezingEnum.Both;
                FlxGrdAnnualIncentive.Rows = 2;
                FlxGrdAnnualIncentive.Cols = rowcount + rowcount + 3;
                FlxGrdAnnualIncentive.WordWrap = true;
                FlxGrdAnnualIncentive[0, 0] = "Item Code";
                FlxGrdAnnualIncentive[0, 1] = "Description";
                FlxGrdAnnualIncentive[1, 0] = "Item Code";
                FlxGrdAnnualIncentive[1, 1] = "Description";
                FlxGrdAnnualIncentive[0, 2] = "Model";
                FlxGrdAnnualIncentive[1, 2] = "Model";
                if (LoadDT.Rows.Count > 0)
                {
                    int r = 3;
                    for (int i = 0; i < LoadDT.Rows.Count; i++)
                    {
                        FlxGrdAnnualIncentive[0, r] = LoadDT.Rows[i]["IncentiveName"].ToString();
                        FlxGrdAnnualIncentive[1, r] = "Rate";
                        FlxGrdAnnualIncentive[0, r + 1] = FlxGrdAnnualIncentive[0, r];
                        FlxGrdAnnualIncentive[1, r + 1] = "Disc(%)";
                        FlxGrdAnnualIncentive.set_ColWidth(r, 100);
                        r = r + 2;

                    }

                }

                FlxGrdAnnualIncentive.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, FlxGrdAnnualIncentive.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                FlxGrdAnnualIncentive.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, FlxGrdAnnualIncentive.Cols - 1, true);
                FlxGrdAnnualIncentive.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, FlxGrdAnnualIncentive.Rows - 1, FlxGrdAnnualIncentive.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                //FlxGrdAnnualIncentive.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, FlxGrdAnnualIncentive.Rows - 1, FlxGrdAnnualIncentive.Cols - 1, true);
                FlxGrdAnnualIncentive.set_MergeRow(0, true);
                FlxGrdAnnualIncentive.set_MergeRow(1, true);
                //set column width
                FlxGrdAnnualIncentive.set_ColWidth(0, 110);
                FlxGrdAnnualIncentive.set_ColWidth(1, 300);
                FlxGrdAnnualIncentive.set_ColWidth(2, 100);
                //settextbox

             
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

       

        private void FrmTurnOverRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.AccyearValidation(TxtFrom, TxtTo, DTPState1, DTPState2);
                TxtDocDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                LoadColumnHeader();
                Fillitem();
                Fill();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid");
                TxtPageNo.Text = "1";
                ComboFill();
                CmbState.SelectedIndex = 0;
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
        }

        private void ComboFill()
        {
            try
            {
                DataTable DtState = new DataTable();
                CmbState.Items.Clear();
                DtState = BL.SelectAnnualincentives("", "", "", "SelectState", "", "", "", "", "",0);
                if (DtState.Rows.Count > 0)
                {

                    CmbState.Items.Add("SELECT");
                    for (int i = 0; i < DtState.Rows.Count; i++)
                    {
                        CmbState.Items.Add(DtState.Rows[i]["StateName"].ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     
      private void FrmTurnOverRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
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

        private void FrmTurnOverRpt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

      private void DTPState1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTPState1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTPState1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void TxtStateFromDt_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void TxtStateToDt_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            {
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void DTPState2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTPState2.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void DTPState2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void label14_Click(object sender, EventArgs e)
        {

        }

        private void CmbState_Enter(object sender, EventArgs e)
        {
            ComboFill();
            CmbState.SelectedIndex = 0;
        }

        private void TxtStateFromDt_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtStateFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
            if (BtnSubmit.Text == "&Submit")
            {
                if (checkdate() == true)
                {
                    return;
                }
            }
          
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }

            if (TxtExdendDate.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (Convert.ToDateTime(TxtExdendDate.Text) < Convert.ToDateTime(TxtTo.Text))
                    {
                        MessageBox.Show("Extend Date Should Be greater than or Equal to Eff To Date", SW.strCompanyName);
                        TxtExdendDate.Text = "";
                        TxtExdendDate.Focus();
                    }
                }
            }
        }

        private void TxtExdendDate_Enter(object sender, EventArgs e)
        {
          
        }

        private void TxtExdendDate_Leave(object sender, EventArgs e)
        {
            if (TxtExdendDate.Text != "")
            {

                if (TxtExdendDate.Text.Length < 10)
                {
                    SW.IsDate(TxtExdendDate.Text);
                    TxtExdendDate.Clear();
                    TxtExdendDate.Focus();
                }
                else
                {
                   if (SW.ValidateLeafYear(TxtExdendDate) == false)
                        {

                            if (Convert.ToDateTime(TxtExdendDate.Text) < Convert.ToDateTime(TxtTo.Text))
                            {
                                MessageBox.Show("Exdend Date Should Be greater than or Equal to Eff To Date", SW.strCompanyName);
                                TxtExdendDate.Text = "";
                                TxtExdendDate.Focus();
                            }
                          
                           
                        }

                        else
                        {
                            MessageBox.Show("Invalid Date");
                            TxtExdendDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            
        }

        private void TxtExdendDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtExdendDate, e);
        }

        private void DTPState1_Validated_1(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("Effective FromDt", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "Effective ToDt") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Focus();
                    }
                }
            }
            if (BtnSubmit.Text == "&Submit")
            {
                if (checkdate() == true)
                {
                    return;
                }
            }

        }

        private void DTPState1_ValueChanged_1(object sender, EventArgs e)
        {
            if (DTPState1.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTPState1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTPState2_Validated_1(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("Effective ToDt", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "Effective FromDt") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
            if (TxtExdendDate.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (Convert.ToDateTime(TxtExdendDate.Text) < Convert.ToDateTime(TxtTo.Text))
                    {
                        MessageBox.Show("Extend Date Should be greater than or Equal to Eff To Date", SW.strCompanyName);
                        TxtExdendDate.Text = "";
                        TxtExdendDate.Focus();
                    }
                }
            }

        }


        
        private void DTPState2_ValueChanged_1(object sender, EventArgs e)
        {
            if (DTPState2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTPState2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void EdDtdp_ValueChanged(object sender, EventArgs e)
        {
            if (EdDtdp.Text != "")
            {
                TxtExdendDate.Text = Convert.ToDateTime(EdDtdp.Text).ToString("dd/MM/yyyy");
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
                if (CmbState.Text == "SELECT")
                {
                    MessageBox.Show("State should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbState.Focus();

                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (checkdate() == true)
                            {
                                return;
                            }
                            if (checkdate1() == true)
                            {
                                return;
                            }
                        }
                     
                            
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);

                                }
                           

                        //}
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

        private void CodeGen()
        {

            _intIncNo = SW.SWGetMaxCode("Tbl_ARDAnnualincentiveHd", "IncNo", "", "", "", "");
            TxtInc.Text = Convert.ToString(_intIncNo);
            TxtDocNo.Text = "AI" + Convert.ToString(string.Format("{0:D5}", _intIncNo));

        }
     
        private void InsertTable(string FlagType)
        {

            try
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("Rate0", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc0", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate1", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc1", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate2", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc2", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate3", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc3", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate4", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc4", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate5", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc5", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate6", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc6", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate7", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc7", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate8", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc8", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate9", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc9", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate10", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc10", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate11", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc11", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate12", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc12", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate13", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc13", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate14", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc14", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate15", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc15", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate16", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc16", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate17", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc17", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate18", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc18", typeof(double)));
                DtData.Columns.Add(new DataColumn("Rate19", typeof(double)));
                DtData.Columns.Add(new DataColumn("Disc19", typeof(double)));
                DtData.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
                DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 2; i < FlxGrdAnnualIncentive.Rows ; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ItemCode"] = Convert.ToString(FlxGrdAnnualIncentive[i, 0]);
                     DRow["DocNo"]=TxtDocNo.Text;

                  
                    int x = 0, y = 0, j = 2;
                       
                        for (int k = 1; k < DtData.Columns.Count; k++)
                        {

                            if (k+2 < FlxGrdAnnualIncentive.Cols)
                            {
                                if (DtData.Columns[k].ToString().Substring(0, 4) == "Rate")
                                {
                                    if (Convert.ToString(FlxGrdAnnualIncentive[i, j + 1]) != "")
                                    {
                                        DRow["Rate" + x + ""] = Convert.ToDouble(FlxGrdAnnualIncentive[i, j + 1]);
                                        x++;
                                    }
                                    else
                                    {
                                        DRow["Rate" + x + ""] = 0;
                                        x++;
                                    }
                                }
                                else if (DtData.Columns[k].ToString().Substring(0, 4) == "Disc")
                                {
                                    if (Convert.ToString(FlxGrdAnnualIncentive[i, j + 1]) != "")
                                    {
                                        DRow["Disc" + y + ""] = Convert.ToDouble(FlxGrdAnnualIncentive[i, j + 1]);
                                        y++;
                                    }
                                    else
                                    {
                                        DRow["Disc" + y + ""] = 0;
                                        y++;
                                    }
                                }
                                j = j + 1;
                            }
                        }
                      
                      

                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDatetime"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow["SlNo"] = Convert.ToInt32(i-1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                   
                }
                foreach (DataRow row in DtAllocate.Rows)
                {
                    for (int m = 1; m < DtAllocate.Columns.Count; m++)
                    {
                        if (String.IsNullOrEmpty(row[m].ToString())) row[m] = "0";
                    }
                }

                string flag = "";
                flag = "1";
                

                DtInsert = BL.ARDAnnualIncentives(TxtDocNo.Text,TxtDocDt.Text,CmbState.Text,TxtFrom.Text,TxtTo.Text,TxtExdendDate.Text,TxtInc.Text,MdlAuto.StrAccYear,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType,TxtRevisionNo.Text,TxtRevisionDate.Text,flag);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Doc No" + " " + TxtDocNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    FlxGrdAnnualIncentive.Row = 2;
                    FlxGrdAnnualIncentive.Col = 3;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTPState1, DTPState2);
                    TxtDocDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtExdendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    EdDtdp.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                    LoadColumnHeader();
                    Fillitem();
                    Fill();
                    ComboFill();
                    CmbState.Enabled = true;
                    TxtRevisionNo.Clear();
                    TxtRevisionDate.Clear();
                    CmbState.SelectedIndex = 0;
                    Grprev.Visible = false;
                    TxtFrom.Enabled = true;
                    DTPState1.Enabled = true;
                    TxtTo.Enabled = true;
                    DTPState2.Enabled = true;
              }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbctrlARDincentives_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (TbctrlARDincentives.SelectedTab.Text == "Edit")
                {
                    FillGrid("FillGrid");
                    if (Convert.ToDouble(FlxGrdEditARdincetive.Rows.Count) > 1)
                    {

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        FillGrid("FillGrid");
                        TxtPageNo.Text = "1";
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        FillGrid("FillGrid");
                    }

                    else
                    {
                        FillGrid("FillGrid");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        SW.AccyearValidation(TxtFrom, TxtTo, DTPState1, DTPState2);
                        DTPState1.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                        
                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //TxtReqByName.Text = MdlAuto.StrUserName;
                        // filter();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void FillGrid(string Event)
        {
            try
            {
                FlxGrdEditARdincetive.Rows.Count = 1;
                DataTable dt = new DataTable();
                if (Event == "FillGrid")
                {
                    dt = BL.SelectAnnualincentives("", "", "", "FillGrid", "", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text,0);
                }
                else if (Event == "TextChanged")
                {
                    dt = BL.SelectAnnualincentives(TxtSDocNo.Text, "", "", "TextChanged", "", "", "", "", "",0);
                }
                else if (Event == "Fill")
                {
                    dt = BL.SelectAnnualincentives("", "", "", "Fill", "", "", "", "", "",0);
                }

                FillData(dt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        private void FillData(DataTable dt)
        {
            try
            {
                FlxGrdEditARdincetive.Rows.Count = 1;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGrdEditARdincetive.Rows.Add();
                        FlxGrdEditARdincetive[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        FlxGrdEditARdincetive[i + 1, 1] = dt.Rows[i]["DocNo"].ToString();
                        FlxGrdEditARdincetive[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["DocDate"]).ToString("dd/MM/yyyy");
                        FlxGrdEditARdincetive[i + 1, 3] = dt.Rows[i]["State"].ToString();
                        FlxGrdEditARdincetive[i + 1, 4] = Convert.ToDateTime(dt.Rows[i]["EffFromDt"]).ToString("dd/MM/yyyy");
                        FlxGrdEditARdincetive[i + 1, 5] = Convert.ToDateTime(dt.Rows[i]["EffToDt"]).ToString("dd/MM/yyyy");
                        FlxGrdEditARdincetive[i + 1, 6] = Convert.ToDateTime(dt.Rows[i]["ExdendDt"]).ToString("dd/MM/yyyy");
                        FlxGrdEditARdincetive[i + 1, 7] = dt.Rows[i]["RevisionNo"].ToString();
                        FlxGrdEditARdincetive[i + 1, 10] = dt.Rows[i]["IncNo"].ToString();

                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdEditARdincetive_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxGrdEditARdincetive.MouseRow > 0)
                {
                    int selectedRow = FlxGrdEditARdincetive.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxGrdEditARdincetive[selectedRow, 1]) != "")
                        {
                           // FrmARDIncentives_Activated("", e);
                            if (FlxGrdEditARdincetive.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtDocNo.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 1]);
                                TxtInc.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 10]);
                                TxtDocDt.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 2]);
                                TxtFrom.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 4]);
                                TxtTo.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 5]);
                                TxtExdendDate.Text = Convert.ToString(FlxGrdEditARdincetive[selectedRow, 6]);

                                DataTable dt = new DataTable();
                                dt = BL.SelectAnnualincentives(FlxGrdEditARdincetive[selectedRow, 1].ToString(), "", "", "EditComboState", "", "", "", "", "",0);
                                if (dt.Rows.Count > 0)
                                {
                                    ComboFill();
                                    CmbState.Text = dt.Rows[0]["State"].ToString();
                                }

                                if (BtnSubmit.Text == "&Update")
                                {
                                    CmbState.Enabled = false;
                                    TxtFrom.Enabled = false;
                                    DTPState1.Enabled = false;
                                    TxtTo.Enabled = false;
                                    DTPState2.Enabled = false;
                                }

                                DisplayDt(Convert.ToString(FlxGrdEditARdincetive[selectedRow, 1]));
                                Checkrevision();
                                TbctrlARDincentives.SelectedTab = TbAdd;
                                FlxGrdEditARdincetive.Col = 1;

                            }
                            else if (FlxGrdEditARdincetive.ColSel == 9)
                            {
                             //   FrmARDIncentives_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                FlxGrdEditARdincetive.Col = 1;
                                //if (SW.ChkReverseData("This Item", "SupGrnDt", "ItemCode", Convert.ToString(GridFItemmat[selectedRow, 1]), "", "", "Goods Receipt Note(Supplier)")==true)
                                //{

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectAnnualincentives(Convert.ToString(FlxGrdEditARdincetive[selectedRow, 1]), "", "", "Delete", "", "", "", "", "",0);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Doc No" + " " + Convert.ToString(FlxGrdEditARdincetive[selectedRow, 1]) + " " + "" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSDocNo.Clear();
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        CmbState.Enabled = true;
                                        ComboFill();
                                        CmbState.SelectedIndex = 0;
                                        LoadColumnHeader();
                                        Fillitem();
                                        Fill();
                                        TxtRevisionNo.Clear();
                                        TxtRevisionDate.Clear();
                                        Grprev.Visible = false;
                                        TxtFrom.Enabled = true;
                                        DTPState1.Enabled = true;
                                        TxtTo.Enabled = true;
                                        DTPState2.Enabled = true;
                                        SW.AccyearValidation(TxtFrom, TxtTo, DTPState1, DTPState2);
                                        TxtDocDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                        TxtExdendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                        EdDtdp.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                                        CmbPageSize.SelectedIndex = 0;
                                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        FillGrid("FillGrid");
                                        TxtPageNo.Text = "1";
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    if (FlxGrdEditARdincetive.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        BtnFirst.Visible = false;
                                        BtnLast.Visible = false;
                                        BtnPrevious.Visible = false;
                                        BtnNext.Visible = false;
                                    }
                                }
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

        public void DisplayDt(String Docno)
        {

            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectAnnualincentives(Docno, "", "", "SelectDt", "", "", "", "", "",0);
                LoadColumnHeader();
                if (DT.Rows.Count > 0)
                {


                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxGrdAnnualIncentive.Rows = FlxGrdAnnualIncentive.Rows + 1;
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 0] = DT.Rows[i]["ItemCode"].ToString();
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 1] = DT.Rows[i]["ItemName"].ToString();
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 2] = DT.Rows[i]["model"].ToString();

                        int x = 0, y = 0, j = 2;

                        for (int k = 0; k < DT.Columns.Count; k++)
                        {

                            if (k + 3 < FlxGrdAnnualIncentive.Cols)
                            {
                                if (DT.Columns[k + 3].ToString().Substring(0, 4) == "Rate")
                                {

                                    FlxGrdAnnualIncentive[i + 2, j + 1] = DT.Rows[i]["Rate" + x + ""];
                                    x++;

                                }
                                else if (DT.Columns[k + 3].ToString().Substring(0, 4) == "Disc")
                                {

                                    FlxGrdAnnualIncentive[i + 2, j + 1] = DT.Rows[i]["Disc" + y + ""];
                                    y++;


                                }
                                j = j + 1;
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


        private void FrmARDIncentives_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrDelete = "1";
            MdlAuto.StrUpate = "1";
        }
        public void Callsearch(string _strOpt)
        {
            try
            {

                switch (_strOpt)
                {

                   case "DocNo":
                   SW.SWComSearch("Marketcallsearch1", "DocNo", "DocNo", "", "", "", "", "", "", "", "", "");
                   break;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "DocNo":
                        TxtSDocNo.Text = FrmViewNew.listvar;
                        break;

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDocNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DocNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ArdIncentive");
            FrmV.ShowDialog(this);
        }

        private void TxtSDocNo_Enter(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
        }

        private void TxtSDocNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("DocNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ArdIncentive");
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

        private void TxtSDocNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DocNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ArdIncentive");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSDocNo_Leave(object sender, EventArgs e)
        {
            LblHelp2.Visible = false;
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtSDocNo.Text != "")
            {
                FillGrid("TextChanged");
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSDocNo.Clear();
            FillGrid("Fill");
            TxtSDocNo.Focus();
        }
        private void Fillitem()
        {
            try
            {
                SelectDT = BL.SelectAnnualincentives("", "", "", "Selectitem", "", "", "", "", "",0);
                if (SelectDT.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDT.Rows.Count; i++)
                    {
                        FlxGrdAnnualIncentive.Rows = FlxGrdAnnualIncentive.Rows + 1;
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 0] = SelectDT.Rows[i]["ItemCode"].ToString();
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 1] = SelectDT.Rows[i]["ItemName"].ToString();
                        FlxGrdAnnualIncentive[FlxGrdAnnualIncentive.Rows - 1, 2] = SelectDT.Rows[i]["model"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Fill()
        {
            try
            {

                for (int i = 2; i < SelectDT.Rows.Count + 2; i++)
                {
                    for (int j = 3; j < LoadDT.Rows.Count + LoadDT.Rows.Count + 3; j++)
                    {
                        if (FlxGrdAnnualIncentive[i, j] == "")
                        {
                            if (String.IsNullOrEmpty(FlxGrdAnnualIncentive[i, j].ToString()))
                            {
                                FlxGrdAnnualIncentive[i, j] = "0";
                            }
                        }
                        else
                        {
                            FlxGrdAnnualIncentive[i, j] = "0";
                        }
                    }


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //*** Pagination ****////start////

        private void CalculateTotalPages(int PageSize)
        {
            try
            {

                PageDt = BL.SelectAnnualincentives("", "", "", "Fill", "", "", "", "","",0);
                int rowCount = PageDt.Rows.Count;
                this.TotalPage = rowCount / PageSize;
                if (rowCount % PageSize > 0) // if remainder is more than  zero 
                {
                    this.TotalPage += 1;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {

            try
            {
                if (FlxGrdEditARdincetive.Rows.Count > 1)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlxGrdEditARdincetive.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlxGrdEditARdincetive.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }

            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                this.CurrentPageIndex = 1;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                if (this.TotalPage > 0)
                {
                    TxtPageNo.Text = "1";
                }
                FillGrid("FillGrid");
                TxtPageNo_Validated("", e);
                FlxGrdEditARdincetive.Focus();
                TxtPageNo.Text = "1";
            }
            catch (Exception ex)
            {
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
                SW.SWCntrlsClear(this);
                ComboFill();
                CmbState.Enabled = true;
                TxtFrom.Enabled = true;
                DTPState1.Enabled = true;
                TxtTo.Enabled = true;
                DTPState2.Enabled = true;
                CmbState.SelectedIndex = 0;
                BtnSubmit.Enabled = true;
                LoadColumnHeader();
                Fillitem();
                Fill();
                TxtRevisionNo.Clear();
                TxtRevisionDate.Clear();
                SW.AccyearValidation(TxtFrom, TxtTo, DTPState1, DTPState2);
                TxtDocDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtExdendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                Grprev.Visible = false;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            }
            
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdAnnualIncentive_KeyPressEdit(object sender, KeyPressEditEventArgs e)
        {
              int selectedrow = FlxGrdAnnualIncentive.Row;
             int selectedcol = FlxGrdAnnualIncentive.Col;

            try
            {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
                {
                    e.Handled = true;
                }

                if (e.KeyChar == '.' && ((TextBoxBase)FlxGrdAnnualIncentive.Editor).Text.IndexOf('.') > -1)
                {
                    e.Handled = true;
                }

                int cursorPosLeft = ((TextBoxBase)FlxGrdAnnualIncentive.Editor).SelectionStart;
                int cursorPosRight = ((TextBoxBase)FlxGrdAnnualIncentive.Editor).SelectionStart + ((TextBoxBase)FlxGrdAnnualIncentive.Editor).SelectionLength;

                string result = ((TextBoxBase)FlxGrdAnnualIncentive.Editor).Text.Substring(0, cursorPosLeft) + e.KeyChar + ((TextBoxBase)FlxGrdAnnualIncentive.Editor).Text.Substring(cursorPosRight);

                string[] parts = result.Split('.');

                if (parts.Length > 1)
                {

                    if (parts[1].Length > 2 || parts.Length > 2)
                    {
                        if (e.KeyChar != '\b')
                        {
                            e.Handled = true;
                        }

                    }

                }


                
                     if (FlxGrdAnnualIncentive[1, selectedcol].ToString().Substring(0, 4) == "Disc")
                    {

                     if (Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol - 1]).ToString("F2") != "0.00")
                     {
                         e.Handled = true;
                     }


                 }
                 else
                 {
                     if (Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol+1]).ToString("F2") != "0.00")
                     {
                         e.Handled = true;
                     }
                 }

            
               }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

          }

        
        private void chkpercentage()
        {

             int selectedrow=FlxGrdAnnualIncentive.Row;
             int selectedcol = FlxGrdAnnualIncentive.Col;

             try
             {
                 if (FlxGrdAnnualIncentive[1, selectedcol].ToString().Substring(0, 4) == "Disc")
                 {
                     string value = Convert.ToString(FlxGrdAnnualIncentive[selectedrow, selectedcol]);
                    
                         if (!string.IsNullOrEmpty(value))
                         {
                            
                             if (SW.SWPercentChk(Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol])) == true)
                             {
                                 FlxGrdAnnualIncentive[selectedrow, selectedcol] = 0;
                             }
                         }
                      else
                     {
                         FlxGrdAnnualIncentive[selectedrow, selectedcol] = 0;
                     }
                 }
                 if(string.IsNullOrEmpty(FlxGrdAnnualIncentive[selectedrow, selectedcol].ToString()))
                 {
                     FlxGrdAnnualIncentive[selectedrow, selectedcol] = 0;
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }

            }



        private void chkdiscount()
        {

            int selectedrow = FlxGrdAnnualIncentive.Row;
            int selectedcol = FlxGrdAnnualIncentive.Col;

            try
            {
                if (FlxGrdAnnualIncentive[1, selectedcol].ToString().Substring(0, 4) == "Disc")
                {
                    if (Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol - 1]).ToString("F2") != "0.00")
                    {

                    }
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

     
         private void FlxGrdAnnualIncentive_AfterEdit(object sender, RowColEventArgs e)
        {
            chkpercentage();
        }

         private void FlxGrdAnnualIncentive_ValidateEdit(object sender, ValidateEditEventArgs e)
         {

             //if (FlxGrdAnnualIncentive.Editor.Text.Split('.').Length > 2)
             //{
             //    MessageBox.Show("Invalid Decimal");
             //    e.Cancel = true;

             //}



         }

         private void FlxGrdAnnualIncentive_SetupEditor(object sender, RowColEventArgs e)
         {
             ((TextBoxBase)FlxGrdAnnualIncentive.Editor).MaxLength = 13;
         }

         private void FlxGrdAnnualIncentive_Click(object sender, EventArgs e)
         {

         }

         private void FlxGrdEditARdincetive_Click(object sender, EventArgs e)
         {

         }

         private void CmbState_SelectedIndexChanged(object sender, EventArgs e)
         {
             DataTable Dt = new DataTable();
             Dt = BL.SelectAnnualincentives("", CmbState.Text, "", "ExdentDate", "", "", "", "", "",0);
             if (Dt.Rows.Count > 0)
             {
                 if (Dt.Rows[0]["ExdendDt"].ToString() == "")
                 {
                     TxtExdendDate.Text = "";
                 }
                 else
                 {
                     TxtExdendDate.Text = Convert.ToDateTime(Dt.Rows[0]["ExdendDt"]).ToString("dd/MM/yyyy");
                 }
                 EdDtdp.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
             }
             else
             {
                 TxtExdendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
             }
            
         }

         private void CmbState_Leave(object sender, EventArgs e)
         {
           
         }


         private void Checkrevision()
         {
             if (StrAction == "Update")
             {

                 Grprev.Visible = true;
                 LblRevisionNo.Visible = true;
                 TxtRevisionNo.Visible = true;
                 TxtRevisionDate.Visible = true;
                 lblEffectiveDt.Visible = true;
                 int count = 0;
                 DataTable dt = new DataTable();
                 dt = BL.SelectAnnualincentives(TxtDocNo.Text, "", "", "SelectRev", "", "", "", "", "", 0);
                 if (dt.Rows.Count > 0)
                 {
                     if (dt.Rows[0]["RevNo"] == DBNull.Value)
                     {
                         count = 1;
                     }
                     else
                     {
                         count = Convert.ToInt32(dt.Rows[0]["RevNo"].ToString());
                         count += 1;
                     }
                     TxtRevisionNo.Text = count.ToString();
                     TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                 }
                 else
                 {
                     lblEffectiveDt.Visible = false;
                     LblRevisionNo.Visible = false;
                     TxtRevisionNo.Visible = false;
                     TxtRevisionDate.Visible = false;
                     TxtRevisionNo.Clear();
                     TxtRevisionDate.Clear();
                 }
                 }
                }

         private void EdDtdp_Validated(object sender, EventArgs e)
         {
             if (TxtExdendDate.Text != "")
             {
                 if (TxtTo.Text != "")
                 {
                     if (Convert.ToDateTime(TxtExdendDate.Text) < Convert.ToDateTime(TxtTo.Text))
                     {
                         MessageBox.Show("Extend Date Should Be greater than or Equal to Eff To Date", SW.strCompanyName);
                         TxtExdendDate.Text = "";
                         TxtExdendDate.Focus();
                     } 
                 }
             }
         }


         private bool checkdate()
         {
             Boolean date = false;
             DataTable Dt = new DataTable();
             Dt = BL.SelectAnnualincentives("", CmbState.Text, "", "ExdentDate", "", "", "", "", "", 0);
             if (Dt.Rows.Count > 0)
             {
                 if (TxtFrom.Text != "")
                 {
                     if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(Dt.Rows[0]["ExdendDt"]))
                     {
                         MessageBox.Show("From Date Should be greater than Extend Date", SW.strCompanyName);
                         TxtFrom.Text = "";
                         TxtFrom.Focus();
                         date = true;
                     }
                 }
             }
             return date;

         }

          private bool checkdate1()
         {
             Boolean date = false;
             if (TxtExdendDate.Text != "")
             {
                 if (TxtTo.Text != "")
                 {
                     if (Convert.ToDateTime(TxtExdendDate.Text) < Convert.ToDateTime(TxtTo.Text))
                     {
                         MessageBox.Show("Extend Date Should be greater than or Equal to Eff To Date", SW.strCompanyName);
                         TxtExdendDate.Text = "";
                         TxtExdendDate.Focus();
                         date = true;
                     }
                 }
             }
             return date;

         }
        


         private void TbEdit_Click(object sender, EventArgs e)
         {

         }

         private void FlxGrdAnnualIncentive_BeforeEdit(object sender, RowColEventArgs e)
         {
             //int selectedrow = FlxGrdAnnualIncentive.Row;
             //int selectedcol = FlxGrdAnnualIncentive.Col;

             //try
             //{
             //    if (FlxGrdAnnualIncentive[1, selectedcol].ToString().Substring(0, 4) == "Disc")
             //    {

             //        if (Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol - 1]).ToString("F2") != "0.00")
             //        {
             //            e.Cancel = true;
             //        }


             //    }
             //    else
             //    {
             //        if (Convert.ToDouble(FlxGrdAnnualIncentive[selectedrow, selectedcol+1]).ToString("F2") != "0.00")
             //        {
             //            e.Cancel = true;
             //        }
             //    }

             //}
             //catch (Exception ex)
             //{
             //    MessageBox.Show(ex.Message.ToString());
             //}
         }

                        
         
    
    }
}
