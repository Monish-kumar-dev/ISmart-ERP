using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing.Printing;
using C1.Win.C1FlexGrid;
using System.IO;

namespace SWOT_MFG
{
    public partial class InOutStockMovementRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow;
        public InOutStockMovementRpt()
        {
            InitializeComponent();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "JobCardBarCodeNo":

                    SW.SWComSearch("ItemMasterCallsearch", "JobCardBar", "JobCardBarCodeNo", "", "", "", "", "", "", "", "", "");

                    break;

                case "Description":
                    SW.SWComSearch("ItemMasterCallsearch", "DescriptionProcess", "Description", TxtJobcardno .Text , "", "", "", "", "", "", "", "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "JobCardBarCodeNo":
                    TxtJobcardno.Text = FrmViewNew.listvar;
                    TxtItemCode.Text = FrmViewNew.ListSubVar;
                    TxtItemName.Text = FrmViewNew.ListSubVar1;
                    break;
                case "Description":
                    TxtDescription.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                if (SW1.SWValidateDateNew(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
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

        private void DTP5_Validated(object sender, EventArgs e)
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

                        if (SW1.SWValidateDateNew(TxtFrom.Text) == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                if (SW1.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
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

        private void DTP6_Validated(object sender, EventArgs e)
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

                        if (SW1.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        TxtTo.Focus();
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobcardno.Text != "" )
                {
                    LoadReport();
                }
                else
                {
                    MessageBox.Show(" Jobcard Bar Code No is must");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void LoadReport()
        {
            FlxGrdINStock.Rows.Count = 1;
            dt.Rows.Clear();

            FlxGrdINStock.Cols.Count = 11;
            // dt = BL.SelectInOutStkMovementRpt(TxtJobcardno.Text, TxtDescription.Text, TxtFrom.Text, TxtTo.Text,"BetweenDates", MdlAuto.StrAccYear);

            //GrdStockLedger.DataSource = dt;
            FlxGrdINStock[0, 0] = "Sl No.";
            FlxGrdINStock[0, 1] = "Transaction Type";
            FlxGrdINStock[0, 2] = "Job Card BarCode No";
            FlxGrdINStock[0, 3] = "Item Code";
            FlxGrdINStock[0, 4] = "Item Name";
            FlxGrdINStock[0, 5] = "Customer Part No";
            //  FlxGrdINStock[0, 6] = "Qty";
            FlxGrdINStock[0, 6] = "Description Process";
            FlxGrdINStock[0, 7] = "Opening Qty";
            FlxGrdINStock[0, 8] = "Inward Qty";
            FlxGrdINStock[0, 9] = "Outward Qty";
            FlxGrdINStock[0, 10] = "Closing Qty";
            FlxGrdINStock.Cols[7].Visible = false;
            //GrdStockLedger.Cols[9].Visible = false;
            //GrdStockLedger.Cols[1].Visible = true;
            //GrdStockLedger.Cols[2].Visible = true;
            //GrdStockLedger.Cols[3].Visible = true;
            //GrdStockLedger.Cols[4].Visible = true;
            //GrdStockLedger.Cols[5].Visible = true;
            //GrdStockLedger.Cols[12].Visible = true;
            //GrdStockLedger.Cols[13].Visible = false;
            dt1.Rows.Clear();
            double tot = 0.0;

                dt1 = BL.SelectInOutStkMovementRpt(TxtJobcardno.Text, TxtDescription.Text, TxtFrom.Text, TxtTo.Text, "ProcessIn", MdlAuto.StrAccYear);
                double inqty = 0.0;
                CellStyle cs = FlxGrdINStock.Styles.Add("First");
                cs.Font = new Font(FlxGrdINStock.Font, FontStyle.Bold);
                FlxGrdINStock.Rows[0].Style = cs;
                FlxGrdINStock.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                if (dt1.Rows.Count > 0)
                {
                    //LblNoRecordFound.Visible = false;
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlxGrdINStock.Rows.Add();
                        // FlxGrdINStock[2, 5]
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 1] = dt1.Rows[i]["TransactionType"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 2] = dt1.Rows[i]["JobCardBarCodeNo"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 4] = dt1.Rows[i]["ItemName"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 5] = dt1.Rows[i]["CustomerPartNo"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 6] = dt1.Rows[i]["DescriptionProcess"].ToString();
                        FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 7] = dt1.Rows[i]["Qty"].ToString();//openqty
                        if (Convert.ToString(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 1]) == "IN")
                        {
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 8] = dt1.Rows[i]["Qty"].ToString();//inqty
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 9] ="0.00";
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10] = Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 8]) + Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 9]);

                        }
                        else
                        {
                            double bal = 0.0;
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 8] = "0.00";
                            bal = (Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10]) + Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 8])) - Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 9]);
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 9] = dt1.Rows[i]["Qty"].ToString();
                            FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10] = bal;
                        }
                        //inqty = double.Parse(dt.Rows[i]["Qty"].ToString()) + double.Parse(dt.Rows[i]["Qty"].ToString()); 
                       //outqty
                         tot = Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10]) - Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10]);

                   



                    }
                    SW.SWRowHeaderNoComp(FlxGrdINStock);
                    FlxGrdINStock.Subtotal(AggregateEnum.Sum, 1, -1, 7, "Opening Qty");
                    FlxGrdINStock.Subtotal(AggregateEnum.Sum, 1, -1, 8, "In Qty");
                    FlxGrdINStock.Subtotal(AggregateEnum.Sum, 1, -1, 9, "Out Qty");
          
                    //FlxGrdINStock.Subtotal(AggregateEnum.Sum, 1, -1, 10, "Closing Qty");

                    //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";
                    //double STkQty = (Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 8].ToString()) + Convert.ToDouble(FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 9].ToString())) - Convert.ToDouble((FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10]).ToString());
                    //FlxGrdINStock.Rows.Add();
                    //FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 7] = inqty.ToString ();
                    FlxGrdINStock[FlxGrdINStock.Rows.Count - 1, 10] = tot;
                    FlxGrdINStock.AutoSizeCols();

                
            }
           
        }

        private void TxtJobcardno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobCardBarCodeNo");
                SWOT_MFG.FrmViewNew  FrmV = new SWOT_MFG.FrmViewNew (this, "InOutMoveRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void InOutStockMovementRpt_Load(object sender, EventArgs e)
        {
            try
            {
               // SW.SWRowHeaderNoComp(GrdStockLedger);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                ///  FillItems();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCardBarCodeNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutMoveRpt");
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

        private void TxtJobcardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCardBarCodeNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutMoveRpt");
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Description");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutMoveRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtDescription_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Description");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutMoveRpt");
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

        private void TxtDescription_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Description");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InOutMoveRpt");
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

        private void BtnRefress_Click(object sender, EventArgs e)
        {
            FlxGrdINStock.Rows.Count = 1;
            TxtJobcardno.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtDescription.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void BTnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdINStock.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            MessageBox.Show("Select JobcardBarCodeNo first");
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTo);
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
                MessageBox.Show(ex.Message.ToString());
            }

        }

    }
}
