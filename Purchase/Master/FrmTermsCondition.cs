using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class FrmTermsCondition : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";

        private string CustomerCode = "";
        public FrmTermsCondition()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtTermsType.Focus();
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

        protected void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_TermsCondition", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {            
                case "Terms":
                    if (TxtTerm.Text == "" && TxtTransType.Text == "")
                    {
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_TermsCondition", "Terms", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if ( TxtTerm.Text != "" && TxtTransType.Text != "")
                    {
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_TermsCondition where TermsCondition = '" + TxtTerm.Text + "' and TermsType = '" + TxtTransType.Text + "'", "Terms", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtTerm.Text == "" && TxtTransType.Text != "")
                    {
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_TermsCondition where  TermsType = '" + TxtTransType.Text + "'", "Terms", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtTerm.Text != "" && TxtTransType.Text == "")
                    {
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_TermsCondition where TermsCondition = '" + TxtTerm.Text + "'", "Terms", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "TermsandConditions":
                    if (TxtSEntryNo.Text == "" && TxtTransType.Text == "")
                    {
                        SW.SWComSearch("select distinct TermsCondition from Tbl_TermsCondition", "TermsandConditions", "TermsCondition", "", this, "", "Terms Condition", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text != "" && TxtTransType.Text != "")
                    {
                        SW.SWComSearch("select distinct TermsCondition from Tbl_TermsCondition where EntryNo = '" + TxtSEntryNo.Text + "' and TermsType = '" + TxtTransType.Text + "'", "TermsandConditions", "TermsCondition", "", this, "", "Terms Condition", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text == "" && TxtTransType.Text != "")
                    {
                        SW.SWComSearch("select distinct TermsCondition from Tbl_TermsCondition where  TermsType = '" + TxtTransType.Text + "'", "TermsandConditions", "TermsCondition", "", this, "", "Terms Condition", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text != "" && TxtTransType.Text == "")
                    {
                        SW.SWComSearch("select distinct TermsCondition from Tbl_TermsCondition where EntryNo = '" + TxtSEntryNo.Text + "'", "TermsandConditions", "TermsCondition", "", this, "", "Terms Condition", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "TermsType":
                    if (TxtSEntryNo.Text == "" && TxtTerm.Text == "")
                    {
                        SW.SWComSearch("select distinct TermsType from Tbl_TermsCondition", "TermsType", "TermsType", "", this, "", "Terms Type", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text != "" && TxtTerm.Text != "")
                    {
                        SW.SWComSearch("select distinct TermsType from Tbl_TermsCondition where EntryNo = '" + TxtSEntryNo.Text + "' and TermsCondition = '" + TxtTerm.Text + "'", "TermsType", "TermsType", "", this, "", "Terms Type", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text == "" && TxtTerm.Text != "")
                    {
                        SW.SWComSearch("select distinct TermsType from Tbl_TermsCondition where  TermsCondition = '" + TxtTerm.Text + "'", "TermsType", "TermsType", "", this, "", "Terms Type", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtSEntryNo.Text != "" && TxtTerm.Text == "")
                    {
                        SW.SWComSearch("select distinct TermsType from Tbl_TermsCondition where EntryNo = '" + TxtSEntryNo.Text + "'", "TermsType", "TermsType", "", this, "", "Terms Type", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Terms":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "TermsandConditions":
                    TxtTerm.Text = FrmView.listvar;
                    break;

                case "TermsType":
                    TxtTransType.Text = FrmView.listvar;
                    break;
            }
        }

        private void FillGrid()
        {
            //con = SW.SwotConnection();
            //con.Open();
            //SFlxGrdMacChkMap.Rows.Count = 1;
            DataTable dt = new DataTable();

            dt = BL.SelectTerms("", "Fill", "", "","","");
            SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            FillData(dt);
        }
        private void FillData(DataTable dt)
        {
            //SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    SFlxGrdMacChkMap.Rows.Add();
                //    //SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["TermsType"].ToString();
                //}
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
            else
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SFlxGrdMacChkMap.Refresh();
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            //dt = BL.SelectCustItemMap("", "Show", "", "");
            //int rowCount = dt.Rows.Count;
            //this.TotalPage = rowCount / PageSize;
            //if (rowCount % PageSize > 0) // if remainder is more than  zero 
            //{
            //    this.TotalPage += 1;
            //}

        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    TxtPageNo.Text = "1";
                }
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void txtPageSize_Validated(object sender, EventArgs e)
        {
            
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
         //   SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                Save();
            }
            else
            {
                StrAction = "Update";
                Save();
            }
        }

        public void Save()
        {
            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
                {
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCustItemMap(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCustItemMap(StrFlagtype);
            }
        }

        private void InsertCustItemMap(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("TermsCondition", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            String EntryDate = SW.SWDateNow().ToString();
            string com = TxtEntryNo.Text + '/' + txtAccYear.Text;
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = com.ToString();
                DRow["TermsCondition"] = Convert.ToString(FlxGrdCustItemMap[i, "TermsCondition"]);
                DRow["SlNo"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String sChkDefault;
            if (ChkDefault.Checked == true)
            {
                sChkDefault = "1";
            }
            else
            {
                sChkDefault = "0";
            }

            dt.Rows.Clear();

            dt = BL.InsertTerms(com, TxtEntryDt.Text, TxtEntryNo.Text, txtAccYear.Text, TxtTermsType.Text, sChkDefault, SWOT_MFG.MdlAuto.StrUserName, 
                SW.SWDateNow().ToString(), Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Terms && Condition");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtTermsType.Focus();
                dt = BL.SelectTerms("", "Default", "", "","","");
                if (dt.Rows.Count > 0)
                {
                    ChkDefault.Enabled = false;
                }
                else
                {
                    ChkDefault.Enabled = true;
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Terms && Condition");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
                TxtTermsType.Focus();
                CodeGen();
                dt = BL.SelectTerms("", "Default", "", "","","");
                if (dt.Rows.Count > 0)
                {
                    ChkDefault.Enabled = false;
                }
                else
                {
                    ChkDefault.Enabled = true;
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            TxtTransType.Clear();
            TxtTerm.Clear();
            //FillGrid();
            DataTable dt = new DataTable();
            dt = BL.SelectTerms("", "ShowAll", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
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
            FillGrid();
            TxtPageNo_Validated("", e);
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSEntryNo.Text.Length == 0)
            {
                TxtSEntryNo.Text = "Press F1 For Choose";
                TxtSEntryNo.ForeColor = Color.LightGray;
            }   
        }
        private void WaterMark()
        {
            //TxtSMacCode.ForeColor = Color.LightGray;
            //TxtSMacCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String CustCode,String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectTerms(CustCode, Type, "", "","","");
            if (dt.Rows.Count > 0)
            {
                txtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtTermsType.Text = dt.Rows[0]["TermsType"].ToString();
                if (Convert.ToString(dt.Rows[0]["DefaultCheck"]).ToString() == "1")
                {
                    ChkDefault.Checked = true;
                }
                else
                {
                    ChkDefault.Checked = false;
                }
            }
        }

        public void DisplayDt( String CustCode,String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectTerms(CustCode, Type, "", "","","");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "TermsCondition"] = DT.Rows[i]["TermsCondition"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    TxtTermsType.ReadOnly = false;
            //}
            //else
            //{
            //    TxtTermsType.ReadOnly = true;
            //}
        }
   
        private void BtnGet_Click(object sender, EventArgs e)
        { 
            //if (TxtSEntryNo.Text != "")
            //{
            //    SFlxGrdMacChkMap.Rows.Count = 1;
            //    DataTable dt = new DataTable();
            //    dt = BL.SelectCustItemMap(CustCode, "SelectHd", "", "");
            //    if (dt.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < dt.Rows.Count; i++)
            //        {
            //            SFlxGrdMacChkMap.Rows.Add();
            //            SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
            //            SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
            //            SFlxGrdMacChkMap[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
            //        }
            //    }
            //    SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            //}   
        }

        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                int selectedRow = SFlxGrdMacChkMap.Row;

                if (SFlxGrdMacChkMap.ColSel == 4)
                {
                    SW.SetFunctionalrights("Purchase", "Terms && Condition");
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    //TxtTermsType.ReadOnly = true;
                    string sp = (Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtEntryNo.Text = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                    DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Select");
                    DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Select");
                    TbCtrlMacChkMap.SelectedTab = Add;
                    SFlxGrdMacChkMap.Col = 1;
                    //FlxGrdCustItemMap.Col = 2;
                }

                else if (SFlxGrdMacChkMap.ColSel == 5)
                {
                    SFlxGrdMacChkMap.Col = 1;

                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        SW.SetFunctionalrights("Purchase", "Terms && Condition");
                        //SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();

                        DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectHd");
                        DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectDt");

                        DeleteDtData = BL.SelectTerms(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Delete", "", "","","");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            FlxGrdCustItemMap.Rows.Count = 1;
                            FlxGrdCustItemMap.Rows.Count = 2;
                            SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");

                            if (SFlxGrdMacChkMap.Rows.Count > 1)
                            {
                                FillGrid();
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                //TxtPageNo.Text = "1";
                                //TxtPageNo.ReadOnly = false;
                                //FlxGrdCustItemMap.Col = 2;
                            }
                            else
                            {
                                FillGrid();
                                //TxtPageNo.Text = "1";
                                //TxtPageNo.ReadOnly = true;
                                BtnFirst.Visible = false;
                                BtnLast.Visible = false;
                                BtnPrevious.Visible = false;
                                BtnNext.Visible = false;
                                //TxtPageNo.Text = "1";
                                //TxtPageNo.ReadOnly = true;
                                //FlxGrdCustItemMap.Col = 2;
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

        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlMacChkMap.SelectedTab.Text == "Edit")
            {
                FillGrid();
                if (Convert.ToDouble(FlxGrdCustItemMap.Rows.Count) > 1)
                {
                    TxtSEntryNo.Clear();
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    //TxtPageNo.ReadOnly = false;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                    dt = BL.SelectTerms("", "Default", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        ChkDefault.Enabled = false;
                    }
                    else
                    {
                        ChkDefault.Enabled = true;
                    }
                }
                else
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    SW.SWCntrlsClear(this);
                    //TxtPageNo.ReadOnly = true;
                    //TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid();
                    CodeGen();
                    //FlxGrdCustItemMap.Rows.Count = 1;
                    //FlxGrdCustItemMap.Rows.Count = 2;
                    dt = BL.SelectTerms("", "Default", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        ChkDefault.Enabled = false;
                    }
                    else
                    {
                        ChkDefault.Enabled = true;
                    }
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    SW.SWCntrlsClear(this);
                    //SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    dt = BL.SelectTerms("", "Default", "", "","","");
                    if (dt.Rows.Count > 0)
                    {
                        ChkDefault.Enabled = false;
                    }
                    else
                    {
                        ChkDefault.Enabled = true;
                    }
                }
            }  
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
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

        private void CmbMainType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMainType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {
            LblRowInsert.Visible = true;
            lblrow.Visible = false;    
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtTransType, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtTransType);
        }

        private void FrmTermsCondition_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Terms && Condition");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmTermsCondition_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Terms && Condition");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 1;
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            SW.SWFormColor(this);
            FillGrid();
            CmbPageSize.SelectedIndex = 0;
            //FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            //TxtPageNo.Text = "1";

            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                FillGrid();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                //FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            }
            else
            {
                FillGrid();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                //TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                //TxtPageNo.Text = "1";
                //TxtPageNo.ReadOnly = true;
                //FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            }
            new FormBorderizer(this.Controls);
            TxtTermsType.Focus();
            WaterMark();
            CodeGen();
            dt = BL.SelectTerms("", "Default", "", "","","");
            if (dt.Rows.Count > 0)
            {
                ChkDefault.Enabled = false;
            }
            else
            {
                ChkDefault.Enabled = true;
            }
        }

        private void FrmTermsCondition_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Terms");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
            FrmV.ShowDialog(this);
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Terms");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
        }

        private void TxtTermsType_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtTermsType.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Tmpvar();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tmpvar()
        {
            String Tmpvar = "";
            Tmpvar = SW.SWGetTblFld("TermsType", "Tbl_TermsCondition", "AccYear", txtAccYear.Text, "TermsType", TxtTermsType.Text, "", "");
            if (Tmpvar != "")
            {
                if (MessageBox.Show("Type already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                {
                    TxtTermsType.Clear();
                    TxtTermsType.Focus();
                }
            }
        }

        private void TxtTermsType_Validated(object sender, EventArgs e)
        {
            if (TxtTermsType.Text != string.Empty && StrAction == "Save")
            {
                if (SW.ChkRepeatData("Tbl_TermsCondition", "TermsType", TxtTermsType.Text) == false)
                {
                    TxtTermsType.Text = "";
                    TxtTermsType.Focus();
                }
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            con = SW.SwotConnection();
            con.Open();
            //SFlxGrdMacChkMap.Rows.Count = 1;
            DataTable dt = new DataTable();

            dt = BL.SelectTerms(TxtSEntryNo.Text, "TextChanged", "", "","","");

            //SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    SFlxGrdMacChkMap.Rows.Add();
                //    //SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["TermsType"].ToString();
                //}
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
        }

        private void TxtTerm_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TermsandConditions");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
            FrmV.ShowDialog(this);
        }

        private void TxtTerm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("TermsandConditions");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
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

        private void TxtTerm_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TermsandConditions");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtTerm_TextChanged(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectTerms("", "termcondition", "", "", TxtTerm.Text, "");
            if (dt.Rows.Count > 0)
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
        }

        private void TxtTransType_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TermsType");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
            FrmV.ShowDialog(this);
        }

        private void TxtTransType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("TermsType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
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

        private void TxtTransType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TermsType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TermsCondition");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtTransType_TextChanged(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectTerms("", "TextChanged", "", "", "", TxtTransType.Text);
            if (dt.Rows.Count > 0)
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
        }  
    }
}
