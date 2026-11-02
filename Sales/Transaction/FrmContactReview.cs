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
    public partial class FrmContactReview : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        public FrmContactReview(string WoNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(WoNo))
            {
                TxtwoNo.Text = WoNo;
                TxtLocCode.Text = SW.SWGet_Name("LocationCode", "Tbl_CustPo1Hd", "WoNo", TxtwoNo.Text);
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", TxtLocCode.Text);
                TxtCustomerCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_CustPo1Hd", "WoNo", TxtwoNo.Text);
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text);
                String Quotation = SW.SWGet_Name("QuotationNo", "Tbl_custpo1hd", "WoNo", WoNo);
                TxtQRev.Text = Convert.ToString(SW.SWGetMaxValue("Tbl_QuotationHd", "RevIncNo", "1", "QuotationNo", Quotation, "1"));
                 LoadDataAuto(WoNo, Quotation, TxtQRev.Text);
            }
           
        }

        private void FrmContactReview_Load(object sender, EventArgs e)
        {

        }
        private void LoadDataAuto(String WoNo, String QuotationNo, String RevNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectContactReview("Process", WoNo, "", RevNo, QuotationNo, "", "", "", "", "", 0, 0);
            if (dt.Rows.Count > 0)
            {
                FlxContactReview.DataSource = null;
                FlxContactReview.DataSource = dt;

                for (int i = 1; i < FlxContactReview.Rows; i++)
                {
                    if (Convert.ToString(FlxContactReview[i, 4]) == "1")
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 1, i, 1, Color.LightBlue);
                    }
                    else if (Convert.ToString(FlxContactReview[i, 5]) == "1")
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 2, i, FlxContactReview.Cols - 1, Color.OrangeRed);
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, i, 2, i, FlxContactReview.Cols - 1, Color.White);
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, i, 2, i, FlxContactReview.Cols - 1, true);
                        BtnSubmit.Enabled = false;
                        ChkAcceptand.Visible = true;
                        String Quation = SW.SWGet_Name("QuotationNo", "Tbl_CustPo1Hd", "WoNo", TxtwoNo.Text);
                        if (Quation == "")
                        {
                            ChkAcceptand.Visible = false;
                            BtnSubmit.Enabled = true;
                        }
                        //ChkAmendment.Visible = true;
                    }
                    else
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 1, i, FlxContactReview.Cols - 1, Color.White);
                    }
                }
                FlxContactReview.set_ColHidden(FlxContactReview.Cols - 2, true);
                FlxContactReview.set_ColHidden(FlxContactReview.Cols - 1, true);
                FlxContactReview.set_ColWidth(1, 200);
                FlxContactReview.set_ColWidth(2, 559);
                FlxContactReview.set_ColWidth(3, 559);
                FlxContactReview.set_ColAlignment(2, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftTop);
                FlxContactReview.set_ColAlignment(3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftTop);
            }
            SW.SWRowHeaderNocomp(FlxContactReview);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ContactWO":
                        SW.SWComSearch("MarketingCallsearch", "ContactWO", "ContactWO", TxtLocCode.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ContactWOEdit":
                        SW.SWComSearch("MarketingCallsearch", "ContactWOEdit", "ContactWOEdit", TxtLocCode.Text, "", "", "", "", "", "", "", "");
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
                    case "ContactWO":
                        TxtwoNo.Text = FrmViewNew.listvar;
                        String Quotation = SW.SWGet_Name("QuotationNo", "Tbl_custpo1hd", "WoNo", FrmViewNew.listvar);
                        TxtQRev.Text = Convert.ToString(SW.SWGetMaxValue("Tbl_QuotationHd", "RevIncNo","1","QuotationNo",Quotation,"1"));
                        TxtCustomerCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = FrmViewNew.ListSubVar2;
                        LoadData(FrmViewNew.listvar, Quotation, TxtQRev.Text);
                     
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ContactWOEdit":
                        TxtwoNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void LoadData(String WoNo,String QuotationNo,String RevNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectContactReview("Process", WoNo, "", RevNo, QuotationNo, "", "", "", "", "",0,0);
            FlxContactReview.Rows = 1;
            FlxContactReview.Cols = 6;
            FlxContactReview[0, 1] = "Part No";
            FlxContactReview[0, 2] = "As Per Quotation";
            FlxContactReview[0, 3] = "Purchase order";
            FlxContactReview.set_ColHidden(4, true);
            FlxContactReview.set_ColHidden(4, false);
            int termsstart = 0;
            int termsend = 0;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    if (Convert.ToString(dt.Rows[i]["Part No"]) != "Terms and Conditions")
                    {
                        FlxContactReview.Rows += 1;
                        FlxContactReview[FlxContactReview.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["Part No"]);
                        FlxContactReview[FlxContactReview.Rows - 1, 2] = Convert.ToString(dt.Rows[i]["As Per Quotation"]);
                        FlxContactReview[FlxContactReview.Rows - 1, 3] = Convert.ToString(dt.Rows[i]["Purchase order"]);
                        FlxContactReview[FlxContactReview.Rows - 1, 4] = Convert.ToString(dt.Rows[i]["id"]);
                        FlxContactReview[FlxContactReview.Rows - 1, 5] = Convert.ToString(dt.Rows[i]["diff"]);
                    }
                    else
                    {
                        termsstart = FlxContactReview.Rows;
                        DataTable dtCount = new DataTable();
                        dtCount = BL.SelectContactReview("Count", WoNo, "", RevNo, QuotationNo, "", "", "", "", "", 0, 0);
                        if (dtCount.Rows.Count > 0)
                        {
                            FlxContactReview.Rows += Convert.ToInt32(dtCount.Rows[0]["DCount"]);
                            termsend = FlxContactReview.Rows;
                            DataTable dtWo = new DataTable();
                            dtWo = BL.SelectContactReview("Wo", WoNo, "", RevNo, QuotationNo, "", "", "", "", "", 0, 0);
                            DataTable dtQ = new DataTable();
                            dtQ = BL.SelectContactReview("Quo", WoNo, "", RevNo, QuotationNo, "", "", "", "", "", 0, 0);
                            if (dtWo.Rows.Count > 0)
                            {
                                for (int w = 0; w < dtWo.Rows.Count; w++)
                                {
                                    if (w == 0)
                                    {
                                        FlxContactReview[FlxContactReview.Rows - (Convert.ToInt32(dtCount.Rows[0]["DCount"]) - 0), 1] = "Terms and Conditions";
                                    }
                                    FlxContactReview[FlxContactReview.Rows - (Convert.ToInt32(dtCount.Rows[0]["DCount"]) - w), 3] = Convert.ToString(dtWo.Rows[w]["Terms"]);
                                }
                               
                            }
                            if (dtQ.Rows.Count > 0)
                            {
                                for (int Q = 0; Q < dtQ.Rows.Count; Q++)
                                {
                                    if (Q == 0)
                                    {
                                        FlxContactReview[FlxContactReview.Rows - (Convert.ToInt32(dtCount.Rows[0]["DCount"]) - 0), 1] = "Terms and Conditions";
                                    }
                                    FlxContactReview[FlxContactReview.Rows - (Convert.ToInt32(dtCount.Rows[0]["DCount"]) - Q), 2] = Convert.ToString(dtQ.Rows[Q]["Terms"]);
                                }
                            }
                        }
                       

                    }
                }

                for (int i = 1; i < FlxContactReview.Rows; i++)
                {
                    if (Convert.ToString(FlxContactReview[i, 4]) == "1")
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 1, i, 1, Color.LightBlue);
                    }
                    else if (Convert.ToString(FlxContactReview[i, 5]) == "1")
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 2, i, FlxContactReview.Cols - 1, Color.OrangeRed);
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, i, 2, i, FlxContactReview.Cols - 1, Color.White);
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, i, 2, i, FlxContactReview.Cols - 1,true);
                        BtnSubmit.Enabled = false;
                        ChkAcceptand.Visible = true;
                        String Quation = SW.SWGet_Name("QuotationNo", "Tbl_CustPo1Hd", "WoNo", TxtwoNo.Text);
                        if (Quation == "")
                        {
                            ChkAcceptand.Visible = false;
                            BtnSubmit.Enabled = true;
                        }
                        //ChkAmendment.Visible = true;
                    }
                    else
                    {
                        FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, i, 1, i, FlxContactReview.Cols - 1, Color.White);
                    }
                }
                if (termsend > 0 && termsstart > 0)
                {
                    for (int Q = termsstart; Q < termsend; Q++)
                    {
                        if (Convert.ToString(FlxContactReview[Q, 2]) != Convert.ToString(FlxContactReview[Q, 3]))
                        {
                            FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, Q, 2, Q, FlxContactReview.Cols - 1, Color.OrangeRed);
                            FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, Q, 2, Q, FlxContactReview.Cols - 1, Color.White);
                            FlxContactReview.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, Q, 2, Q, FlxContactReview.Cols - 1, true);
                            BtnSubmit.Enabled = false;
                            ChkAcceptand.Visible = true;
                            String Quation = SW.SWGet_Name("QuotationNo", "Tbl_CustPo1Hd", "WoNo", TxtwoNo.Text);
                            if (Quation == "")
                            {
                                ChkAcceptand.Visible = false;
                                BtnSubmit.Enabled = true;
                            }
                        }
                    }
                }
                FlxContactReview.set_ColHidden(FlxContactReview.Cols - 2, true);
                FlxContactReview.set_ColHidden(FlxContactReview.Cols - 1, true);
                FlxContactReview.set_ColWidth(1, 200);
                FlxContactReview.set_ColWidth(2, 559);
                FlxContactReview.set_ColWidth(3, 559);
                FlxContactReview.set_ColAlignment(2, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftTop);
                FlxContactReview.set_ColAlignment(3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftTop);
            }
            SW.SWRowHeaderNocomp(FlxContactReview);
        }

        private void TxtwoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ContactWO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtwoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ContactWO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtwoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ContactWO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtwoNo_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void TxtwoNo_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
               
                if (BtnSubmit.Text == "&Generate Work Order")
                {
                   
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                InsertTable(StrFlagtype);
            }
            if (StrAction == "Save1")
            {
                StrFlagtype = "Insert";
                InsertTableNew(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }
        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            int Accept = 0, Amendment = 0;
            //if (ChkAmendment.Checked == true)
            //{
            //    Amendment = 1;
            //}
            //else
            //{
            //    Amendment = 0;
            //}
            if (ChkAcceptand.Checked == true)
            {
                Accept = 1;
            }
            else
            {
                Accept = 0;
            }
            String Quotation = SW.SWGet_Name("QuotationNo", "Tbl_custpo1hd", "WoNo", TxtwoNo.Text);
            dt = BL.SelectContactReview("Insert", TxtwoNo.Text, MdlAuto.StrAccYearNew, TxtQRev.Text, Quotation, TxtLocCode.Text, TxtCustomerCode.Text, "", MdlAuto.SystemIP, MdlAuto.StrUserName, Amendment,Accept);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
               // SW.SWFormButtonStatus(this, "Save");
                FlxContactReview.DataSource = null;
                FlxContactReview.Rows = 1;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void InsertTableNew(String Type)
        {
            DataTable dt = new DataTable();
            int Accept = 0, Amendment = 0;
            //if (ChkAmendment.Checked == true)
            //{
            //    Amendment = 1;
            //}
            //else
            //{
            //    Amendment = 0;
            //}
            if (ChkAcceptand.Checked == true)
            {
                Accept = 1;
            }
            else
            {
                Accept = 0;
            }
            String Quotation = SW.SWGet_Name("QuotationNo", "Tbl_custpo1hd", "WoNo", TxtwoNo.Text);
            dt = BL.SelectContactReviewNew("Insert", TxtwoNo.Text, MdlAuto.StrAccYearNew, TxtQRev.Text, Quotation, TxtLocCode.Text, TxtCustomerCode.Text, "", MdlAuto.SystemIP, MdlAuto.StrUserName, Amendment, Accept);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                // SW.SWFormButtonStatus(this, "Save");
                FlxContactReview.DataSource = null;
                FlxContactReview.Rows = 1;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            StrAction = "Save";
            //SW.SWFormButtonStatus(this, "Save");
            FlxContactReview.DataSource = null;
            FlxContactReview.Rows = 1;
            BtnSubmit.Enabled = true;
        }

        private void FlxContact_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlxContact.Row;
                if (FlxContact.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxContact[selectedRow, 1]) != "")
                        {
                            if (FlxContact.ColSel == 4)
                            {

                                StrAction = "Update";
                                //BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxContact[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                DataTable dt = new DataTable();
                                dt = BL.SelectContactReview("SelectHd", Convert.ToString(FlxContact[selectedRow, 1]), "", Convert.ToString(FlxContact[selectedRow, 3]), Convert.ToString(FlxContact[selectedRow, 2]), "", "", "", "", "",0,0);
                                if (dt.Rows.Count > 0)
                                {
                                    TxtLocCode.Text = Convert.ToString(dt.Rows[0]["LocationCode"]);
                                    TxtLocName.Text = Convert.ToString(dt.Rows[0]["LocationName"]);
                                    TxtCustomerCode.Text = Convert.ToString(dt.Rows[0]["CustomerCode"]);
                                    TxtCustName.Text = Convert.ToString(dt.Rows[0]["CustomerName"]);
                                    TxtwoNo.Text = Convert.ToString(dt.Rows[0]["WoNo"]);
                                    TxtQRev.Text = Convert.ToString(dt.Rows[0]["QRevNo"]);

                                }
                                LoadData(Convert.ToString(FlxContact[selectedRow, 1]), Convert.ToString(FlxContact[selectedRow, 2]), Convert.ToString(FlxContact[selectedRow, 3]));
                                BtnSubmit.Enabled = false;
                                TbCntrl.SelectedTab = TbAdd;
                               // SW.SWFormButtonStatus(this, "Update");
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
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FlxContact.Rows.Count = 1;
            Filldt = BL.SelectContactReview("SelectDetail", "", "", "", "", "", "", "", "", "",0,0);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxContact.Rows.Add();
                    FlxContact[FlxContact.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["WoNo"]);
                    FlxContact[FlxContact.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["QuotationNo"]);
                    FlxContact[FlxContact.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["QRevNo"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxContact);
        }
        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrl.SelectedTab.Text == "Edit")
                {
                    FlxContact.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlxContact.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                    }
                    BtnSubmit.Enabled = true;
                }
                SW.SWRowHeaderNoComp(FlxContact);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWono_TextChanged(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FlxContact.Rows.Count = 1;
            Filldt = BL.SelectContactReview("TextChanged", TxtSWono.Text, "", "", "", "", "", "", "", "",0,0);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxContact.Rows.Add();
                    FlxContact[FlxContact.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["WoNo"]);
                    FlxContact[FlxContact.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["QuotationNo"]);
                    FlxContact[FlxContact.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["QRevNo"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxContact);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid();
        }

        private void TxtSWono_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ContactWOEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWono_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ContactWOEdit");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWono_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ContactWOEdit");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContactReview");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWono_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtSWono_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            StrAction = "Save";
            //SW.SWFormButtonStatus(this, "Save");
            FlxContactReview.DataSource = null;
            FlxContactReview.Rows = 1;
            BtnSubmit.Enabled = true;
        }

        private void ChkAcceptand_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAcceptand.Checked == true)
            {
                //if (ChkAmendment.Checked == true)
                //{
                //    ChkAmendment.Checked = false;
                //}
                //BtnSubmit.Enabled = true;
                BtnSubmit.Visible = false;
                BtnMovedToApproval.Visible = true;
            }
            else
            {
                BtnSubmit.Visible = true;
                BtnMovedToApproval.Visible = false;
            }
        }

        private void ChkAmendment_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkAmendment.Checked == true)
            //{
            //    if (ChkAcceptand.Checked == true)
            //    {
            //        ChkAcceptand.Checked = false;
            //    }
            //    BtnSubmit.Enabled = false;
            //}
            //else
            //{
            //    BtnSubmit.Enabled = false;
            //}
        }

        private void BtnMovedToApproval_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Moved to Approval")
            {

                StrAction = "Save1";
            }
            else
            {
                StrAction = "Update";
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
