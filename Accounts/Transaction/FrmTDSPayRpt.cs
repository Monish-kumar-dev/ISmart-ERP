using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmTDSPayRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmTDSPayRpt()
        {
            InitializeComponent();
        }

        #region "TDS Taxable Code"

        private void FlxRowName1()
        {
            FlxTDS.Rows.Count = 4;
            FlxTDS.Rows.Fixed = 4;
            FlxTDS.Cols.Count = 6;

            FlxTDS.AllowMerging = AllowMergingEnum.FixedOnly;
            FlxTDS.AllowDragging = AllowDraggingEnum.Both;
            FlxTDS.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[0, i] = SW.strCompanyName.ToUpper();
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[1, i] = "T.D.S. Payable";
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[2, i] = "Period from  " + Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");

            /* Below Code For Merge to FlexGrid */
            FlxTDS.Rows[0].AllowMerging = true;
            FlxTDS.Rows[1].AllowMerging = true;
            FlxTDS.Rows[2].AllowMerging = true;

            /* Below Code For Font to FlexGrid*/

            CellStyle cs = FlxTDS.Styles.Add("First");
            cs.Font = new Font(FlxTDS.Font, FontStyle.Bold);
            FlxTDS.Rows[0].Style = cs;
            FlxTDS.Rows[1].Style = cs;
            FlxTDS.Rows[2].Style = cs;
            FlxTDS.Rows[3].Style = cs;

            /* Below Code For Text Alignment to FlexGrid*/
            FlxTDS.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            /* Below Code For Give Grid Field Name to FlexGrid*/
            FlxTDS[3, 0] = "Sl.No.";
            FlxTDS[3, 1] = "Date";
            FlxTDS[3, 2] = "Employee Code";
            FlxTDS[3, 3] = "Employee Name";
            FlxTDS[3, 4] = "Salary Paid Amount";
            FlxTDS[3, 5] = "TDS Amount";
            //FlxTDS[3, 6] = "TDS Type";
            //FlxTDS[3, 7] = "Party Type";
            //FlxTDS[3, 8] = "Paid Amount";
            //FlxTDS[3, 9] = "Rate of TDS";
            //FlxTDS[3, 10] = "TDS";
        }
        private void FlxRowName()
        {
            FlxTDS.Rows.Count = 4;
            FlxTDS.Rows.Fixed = 4;
            FlxTDS.Cols.Count = 13;

            FlxTDS.AllowMerging = AllowMergingEnum.FixedOnly;
            FlxTDS.AllowDragging = AllowDraggingEnum.Both;
            FlxTDS.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[0, i] = SW.strCompanyName.ToUpper();
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[1, i] = "T.D.S. Payable";
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[2, i] = "Period from  " + Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");

            /* Below Code For Merge to FlexGrid */
            FlxTDS.Rows[0].AllowMerging = true;
            FlxTDS.Rows[1].AllowMerging = true;
            FlxTDS.Rows[2].AllowMerging = true;

            /* Below Code For Font to FlexGrid*/

            CellStyle cs = FlxTDS.Styles.Add("First");
            cs.Font = new Font(FlxTDS.Font, FontStyle.Bold);
            FlxTDS.Rows[0].Style = cs;
            FlxTDS.Rows[1].Style = cs;
            FlxTDS.Rows[2].Style = cs;
            FlxTDS.Rows[3].Style = cs;

            /* Below Code For Text Alignment to FlexGrid*/
            FlxTDS.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            /* Below Code For Give Grid Field Name to FlexGrid*/
            FlxTDS[3, 0] = "Location";
            FlxTDS[3, 1] = "Voucher Type";
            FlxTDS[3, 2] = "Voucher No";
            FlxTDS[3, 3] = "Date";


            FlxTDS[3, 4] = "Bill No";
            FlxTDS[3, 5] = "Bill Date";

            FlxTDS[3, 6] = "Name of the Service Provider";
            FlxTDS[3, 7] = "PAN";
            FlxTDS[3, 8] = "TDS Type";
            FlxTDS[3, 9] = "Party Type";
            FlxTDS[3, 10] = "Paid Amount";
            FlxTDS[3, 11] = "Rate of TDS";
            FlxTDS[3, 12] = "TDS";

        }

        private void BtnProcessData_Click(object sender, EventArgs e)
        {
            if (CmbTDS.Text == "SALARY")
            {
                LoadSalaryRpt();
            }
            else
            {
                //Dates();
                FlxRowName();
                DataTable DTTds = BL.SelectTDSPayable(CmbTDS.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "TDS");
                if (DTTds.Rows.Count > 0)
                {
                    for (int i = 0; i < DTTds.Rows.Count; i++)
                    {
                        FlxTDS.Rows.Add();
                        FlxTDS[FlxTDS.Rows.Count - 1, 0] = DTTds.Rows[i]["LocationName"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 1] = DTTds.Rows[i]["VoucherType"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 2] = DTTds.Rows[i]["VoucherNo"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 3] = Convert.ToDateTime(DTTds.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");

                        FlxTDS[FlxTDS.Rows.Count - 1, 4] = DTTds.Rows[i]["BillNo"].ToString();

                        String DcDate;
                        DcDate = Convert.ToString(DTTds.Rows[i]["BillDate"].ToString());
                        if (DcDate.ToString() == "")
                        {
                            FlxTDS[FlxTDS.Rows.Count - 1, 5] = "";
                        }
                        else
                        {
                            FlxTDS[FlxTDS.Rows.Count - 1, 5] = Convert.ToDateTime(DTTds.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        


                        FlxTDS[FlxTDS.Rows.Count - 1, 6] = DTTds.Rows[i]["PartyName"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 7] = DTTds.Rows[i]["PanNo"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 8] = DTTds.Rows[i]["TDSTypeName"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 9] = DTTds.Rows[i]["PartyType"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 10] = DTTds.Rows[i]["TdsValue"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 11] = DTTds.Rows[i]["TdsPerchentage"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 12] = DTTds.Rows[i]["TdsAmount"].ToString();
                    }
                    DataTable DTTdsTotal = BL.SelectTDSPayable(CmbTDS.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "Total");
                    {
                        if (DTTdsTotal.Rows.Count > 0)
                        {
                            FlxTDS.Rows.Add();
                            FlxTDS[FlxTDS.Rows.Count - 1, 7] = "TOTAL :";
                            FlxTDS[FlxTDS.Rows.Count - 1, 10] = DTTdsTotal.Rows[0]["TotTdsValue"].ToString();
                            FlxTDS[FlxTDS.Rows.Count - 1, 11] = DTTdsTotal.Rows[0]["Per"].ToString();
                            FlxTDS[FlxTDS.Rows.Count - 1, 12] = DTTdsTotal.Rows[0]["TotTds"].ToString();

                            CellStyle cs1 = FlxTDS.Styles.Add("First");
                            cs1.Font = new Font(FlxTDS.Font, FontStyle.Bold);
                            FlxTDS.Rows[FlxTDS.Rows.Count - 1].Style = cs1;
                            /*Below Code For Give Color To Particular Column in FlexGrid */
                            FlxTDS.Rows[FlxTDS.Rows.Count - 1].StyleNew.BackColor = Color.LightGray;
                        }
                    }
                }


                /*Below Code For Auto Size Grid Columns*/
                FlxTDS.AutoSizeCols();
                /*Below Code For Give Particular Size to Grid Column*/
                FlxTDS.Cols[4].Width = 280;
                FlxTDS.Cols[5].Width = 100;
            }
        }

        private void LoadSalaryRpt()
        {
            FlxRowName1();
            DataTable DTSal = BL.SelectSalaryTDSPayable("", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "SalaryTDS");
            if (DTSal.Rows.Count > 0)
            {
                for (int i = 0; i < DTSal.Rows.Count; i++)
                {
                    FlxTDS.Rows.Add();
                    //FlxTDS[FlxTDS.Rows.Count - 1, 0] = DTSal.Rows[i]["LocationName"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 1] = Convert.ToDateTime(DTSal.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FlxTDS[FlxTDS.Rows.Count - 1, 2] = DTSal.Rows[i]["EmployeeCode"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 3] = DTSal.Rows[i]["EmployeeName"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 4] = DTSal.Rows[i]["SalaryaPaidAmt"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 5] = DTSal.Rows[i]["TdsAmt"].ToString();
               
                }
                DataTable DTTdsTotal = BL.SelectSalaryTDSPayable("", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "SalaryTotal");
                {
                    if (DTTdsTotal.Rows.Count > 0)
                    {
                        FlxTDS.Rows.Add();
                        FlxTDS[FlxTDS.Rows.Count - 1, 3] = "TOTAL :";
                        FlxTDS[FlxTDS.Rows.Count - 1, 4] = DTTdsTotal.Rows[0]["salary"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 5] = DTTdsTotal.Rows[0]["Tds"].ToString();
                       
                        CellStyle cs1 = FlxTDS.Styles.Add("First");
                        cs1.Font = new Font(FlxTDS.Font, FontStyle.Bold);
                        FlxTDS.Rows[FlxTDS.Rows.Count - 1].Style = cs1;
                        /*Below Code For Give Color To Particular Column in FlexGrid */
                        FlxTDS.Rows[FlxTDS.Rows.Count - 1].StyleNew.BackColor = Color.LightGray;
                    }
                }
            }


            /*Below Code For Auto Size Grid Columns*/
            FlxTDS.AutoSizeCols();
            /*Below Code For Give Particular Size to Grid Column*/
            FlxTDS.Cols[2].Width = 100;
            FlxTDS.Cols[3].Width = 200;  
        }

        #endregion

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Dates();
            FlxTDS.Rows.Count = 4;
            CmbTDS.SelectedIndex = -1;
            RadPartiCular.Checked = true;
        }

        private void Dates()
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }    

        private void FrmTDSPayRpt_Load(object sender, EventArgs e)
        {
            Dates();
            DataTable DtTds = new DataTable();
            DtTds = BL.SelectTDSPayable("", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "TDSType");
            if (DtTds.Rows.Count > 0)
            {
                for (int i = 0; i < DtTds.Rows.Count; i++)
                {
                    CmbTDS.Items.Add(DtTds.Rows[i]["TDSTypeName"].ToString());
                }
            }
            FlxRowName();
            CmbTDS.SelectedIndex = -1;
            RadPartiCular.Checked = true;
        }

        private void FrmTDSPayRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmTDSPayRpt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BTnExport_Click(object sender, EventArgs e)
        {
            if (FlxTDS.Rows.Count > FlxTDS.Rows.Fixed)
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxTDS.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            if (FlxTDS.Rows.Count > FlxTDS.Rows.Fixed)
            {
                PrintDocument pd = FlxTDS.PrintParameters.PrintDocument;
                pd.DefaultPageSettings.Landscape = true;
                Margins m = pd.DefaultPageSettings.Margins;
                m.Left = 25;
                m.Right = 25;
                m.Top = 25;
                m.Bottom = 25;
                FlxTDS.PrintGrid("TDS",
                    PrintGridFlags.ShowPreviewDialog |
                    PrintGridFlags.ActualSize);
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Focus();
                    }
                }
            }
        }

        private void RadAllDeal_CheckedChanged(object sender, EventArgs e)
        {
            ChkRadiobutton();
        }

        private void RadPartiCular_CheckedChanged(object sender, EventArgs e)
        {
            ChkRadiobutton();
        }

        private void ChkRadiobutton()
        {
            if (RadAllDeal.Checked == true)
            {
                RadPartiCular.Checked = false; CmbTDS.SelectedIndex = -1; CmbTDS.Enabled = false; FlxTDS.Rows.Count = 4;
            }
            else if (RadPartiCular.Checked == true)
            {
                RadAllDeal.Checked = false; CmbTDS.Enabled = true; FlxTDS.Rows.Count = 4;
            }
        }

        #region "Coding For Summary"


        private void FlxRowNameFORSummaryRpt()
        {
            FlxTDS.Rows.Count = 5;
            FlxTDS.Rows.Fixed = 5;
            FlxTDS.Cols.Count = 7;

            FlxTDS.AllowMerging = AllowMergingEnum.FixedOnly;
            FlxTDS.AllowDragging = AllowDraggingEnum.Both;
            FlxTDS.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[0, i] = SW.strCompanyName.ToUpper();
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[1, i] = "T.D.S. Summary";
            for (int i = 0; i < FlxTDS.Cols.Count; i++)
                FlxTDS[2, i] = "Period from  " + Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");

            /* Below Code For Merge to FlexGrid */
            FlxTDS.Rows[0].AllowMerging = true;
            FlxTDS.Rows[1].AllowMerging = true;
            FlxTDS.Rows[2].AllowMerging = true;
            FlxTDS.Rows[3].AllowMerging = true;
            FlxTDS.Rows[4].AllowMerging = true;

            /* Below Code For Font to FlexGrid*/

            CellStyle cs = FlxTDS.Styles.Add("First");
            cs.Font = new Font(FlxTDS.Font, FontStyle.Bold);
            FlxTDS.Rows[0].Style = cs;
            FlxTDS.Rows[1].Style = cs;
            FlxTDS.Rows[2].Style = cs;
            FlxTDS.Rows[3].Style = cs;
            FlxTDS.Rows[4].Style = cs;

            /* Below Code For Text Alignment to FlexGrid*/
            FlxTDS.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxTDS.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            /* Below Code For Give Grid Field Name to FlexGrid*/
            FlxTDS[3, 0] = "Section";
            FlxTDS[3, 1] = "Nature Of Payment";
            FlxTDS[3, 2] = "Paid Amount";
            FlxTDS[3, 3] = "Paid Amount";
            FlxTDS[3, 4] = "TDS Amount";
            FlxTDS[3, 5] = "TDS Amount";
            FlxTDS[3, 6] = "Total Payable";

            FlxTDS[4, 0] = "Section";
            FlxTDS[4, 1] = "Nature Of Payment";
            FlxTDS[4, 2] = "Company";
            FlxTDS[4, 3] = "Other than Company";
            FlxTDS[4, 4] = "Company";
            FlxTDS[4, 5] = "Other than Company";
            FlxTDS[4, 6] = "Total Payable";
        }

        private void BtnSummary_Click(object sender, EventArgs e)
        {
            FlxRowNameFORSummaryRpt();

            DataTable DTTds = BL.SelectTDSPayable(CmbTDS.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "TDSSummary");
            if (DTTds.Rows.Count > 0)
            {
                for (int i = 0; i < DTTds.Rows.Count; i++)
                {
                    FlxTDS.Rows.Add();
                    FlxTDS[FlxTDS.Rows.Count - 1, 0] = DTTds.Rows[i]["Section"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 1] = DTTds.Rows[i]["TDSTypeName"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 2] = DTTds.Rows[i]["CompanyValue"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 3] = DTTds.Rows[i]["OtherValue"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 4] = DTTds.Rows[i]["CompanyTDSamount"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 5] = DTTds.Rows[i]["OtherTds"].ToString();
                    FlxTDS[FlxTDS.Rows.Count - 1, 6] = DTTds.Rows[i]["TotalPay"].ToString();
                }
                DataTable DTTdsTotal = BL.SelectTDSPayable(CmbTDS.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "TotalSummary");
                {
                    if (DTTdsTotal.Rows.Count > 0)
                    {
                        FlxTDS.Rows.Add();
                        FlxTDS[FlxTDS.Rows.Count - 1, 1] = "TOTAL :";
                        FlxTDS[FlxTDS.Rows.Count - 1, 2] = DTTdsTotal.Rows[0]["CompanyValue"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 3] = DTTdsTotal.Rows[0]["OtherValue"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 4] = DTTdsTotal.Rows[0]["CompanyTDSamount"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 5] = DTTdsTotal.Rows[0]["OtherTds"].ToString();
                        FlxTDS[FlxTDS.Rows.Count - 1, 6] = DTTdsTotal.Rows[0]["TotalPay"].ToString();

                        CellStyle cs1 = FlxTDS.Styles.Add("First");
                        cs1.Font = new Font(FlxTDS.Font, FontStyle.Bold);
                        FlxTDS.Rows[FlxTDS.Rows.Count - 1].Style = cs1;
                        /*Below Code For Give Color To Particular Column in FlexGrid */
                        FlxTDS.Rows[FlxTDS.Rows.Count - 1].StyleNew.BackColor = Color.LightGray;
                    }
                }
            }

            FlxTDS.AutoSizeCols();
            /*Below Code For Give Particular Size to Grid Column*/
            FlxTDS.Cols[0].Width = 180;
            FlxTDS.Cols[1].Width = 400;
            FlxTDS.Cols[0].Width = 220;
            FlxTDS.Cols[0].Width = 220;
            FlxTDS.Cols[0].Width = 220;
            FlxTDS.Cols[0].Width = 220;
            FlxTDS.Cols[0].Width = 250;  
        }


        #endregion

        private void CmbTDS_SelectedIndexChanged(object sender, EventArgs e)
        {
            FlxTDS.Rows.Count = 4;
        }

    }
}
