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
using System.Collections;
using System.Diagnostics;
using ClosedXML.Excel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop;
using Microsoft.Office.Interop.Excel;

     

namespace  SWOT_MFG
{
    public partial class SC_IncomingGST : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        public SC_IncomingGST()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                dt1.Rows.Clear();
                LoadBindReport();
                
                FlxGrdIn.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LoadBindReport()
        {
            FlxGrdIn.DataSource = null;
            System.Data.DataTable dt = new System.Data.DataTable();

            if (MdlAuto.ScInComing == 1)
            {
                dt = BL.SelectIncoming(TxtGrnNo.Text, "", "", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "Inward");
            }
            else if (MdlAuto.ScInComing == 2)
            {
                dt = BL.SelectIncoming(TxtGrnNo.Text, "", "", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "Outward");
            }

             
            FlxGrdIn.DataSource = dt;
            dt1 = dt.Copy();
            FlxGrdIn.AutoSizeCols();
            //SW.SWRowHeaderNoComp(FlxGrdIn);
        }

        private void DTP1_Validated(object sender, EventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {  
            if (DTP2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtGrnNo.Clear();
            FlxGrdIn.DataSource = null;
            dt1.Rows.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {


            Cursor.Current = Cursors.WaitCursor;
            System.Data.DataTable dt = new System.Data.DataTable();

            if (dt1.Rows.Count > 0)
            {
                //Microsoft.Office.Interop.Excel.Application ExcelApp = new Microsoft.Office.Interop.Excel.Application();
                //Worksheet ExcelWorkSheet = null;
                //ExcelApp.Visible = true;
                Microsoft.Office.Interop.Excel.Application ExcelApp = new Microsoft.Office.Interop.Excel.Application();
                Workbook ExcelWorkBook = null;
                Worksheet ExcelWorkSheet = null;
                ExcelWorkBook = ExcelApp.Workbooks.Add();
                XLWorkbook wb = new XLWorkbook();





                //Exportexcel(DtGR, Convert.ToString(dt.Rows[i]["AccCode"]),folderPath,i);
                //ExcelApp.Worksheets.Add(DtGR, Convert.ToString(dt.Rows[i]["AccCode"]));
                //var worksheet = (Microsoft.Office.Interop.Excel.Worksheet)workbook.Worksheets.Add();
                ////var workbook = Microsoft.Office.Interop.Excel.Workbooks.Add(Type.Missing);
                //var xlNewSheet = (Excel.Worksheet)worksheets.Add(worksheets[1],
                //    Type.Missing, Type.Missing, Type.Missing);
                //xlNewSheet.Name = "newsheet";
                //xlNewSheet.Cells[1, 1] = "New sheet content";
                var ws = wb.Worksheets.Add(dt1, "test");
                ws.Row(1).InsertRowsAbove(1);
                //int Col = ws.Range("A2:k2").RowsUsed().Count();
                ws.Range("A1:N1").Value = "Challan detail if goods sent to another Job Worker";
                ws.Range("A1:N1").Merge();
                ws.Range("O1:R1").Value = "Invoice detail in case supplied from premises of Job Worker";
                ws.Range("O1:R1").Merge();
                ws.Rows(1, 1).Style.Fill.BackgroundColor = XLColor.LightBlue;
                ws.Rows(1, 1).Style.Font.Bold = true;
                ws.Row(1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ExcelWorkSheet = (Microsoft.Office.Interop.Excel.Worksheet)ExcelWorkBook.ActiveSheet;
                //wb.sheet.Name = Convert.ToString(dt.Rows[i]["AccCode"]);

                //ExcelWorkSheet.SaveAs(folderPath + "ResponseFile.xlsx");
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    wb.SaveAs(sfd.FileName);
                    ExcelApp.DisplayAlerts = false;
                    System.Diagnostics.Process.Start(sfd.FileName);
                    ExcelApp.DisplayAlerts = false;
                }
                else
                {
                    ExcelWorkBook.Close();
                    ExcelApp.Quit();
                    Marshal.ReleaseComObject(ExcelWorkSheet);
                    Marshal.ReleaseComObject(ExcelWorkBook);
                    Marshal.ReleaseComObject(ExcelApp);
                }
                Cursor.Current = Cursors.Default;
                MessageBox.Show("Excel Generated SuccessFully", SW.strCompanyName);
                Cursor.Current = Cursors.Default;

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
            }




            //SaveFileDialog sfd = new SaveFileDialog();
            //sfd.Filter = "Excel (*.xls)|*.xls";

            //if (sfd.ShowDialog() == DialogResult.OK)
            //{

            //    FlxGrdIn.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
            //    System.Diagnostics.Process.Start(sfd.FileName);

            //}
            
            
          
        }

        private void BtnPrnt_Click(object sender, EventArgs e)
        {
            PrintDocument pdc = FlxGrdIn.PrintParameters.PrintDocument;
            pdc.DefaultPageSettings.Landscape = true;
            Margins m = pdc.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdIn.PrintGrid("Subtotals", PrintGridFlags.ShowPreviewDialog | PrintGridFlags.ActualSize);
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GrnNumber":
                        if (MdlAuto.ScInComing == 1)
                        {
                            SW.SWComSearch("IncomingCallSearch", "GRNNO", "GrnNumber", "", "", "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("IncomingCallSearch", "ITEMCODENEW", "GrnNumber", "", "", "", "", "", "", "", "", "");
                        }
                        break;

                    case "ItemCode":
                        SW.SWComSearch("IncomingCallSearch", "ITEMCODENEW", "ItemCode","","", "", "", "", "", "", "", "");
                        break;

                    case "SubConco":
                        SW.SWComSearch("IncomingCallSearch", "SUBCONCO", "SubConco", "", "", "", "", "", "", "", "", "");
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
                    case "GrnNumber":
                        TxtGrnNo.Text = FrmViewNew.listvar;   
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GrnNumber");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GrnNumber");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("GrnNumber");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {   
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                Callsearch("SubConco");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("SubConco");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_KeyPress(object sender, KeyPressEventArgs e)
        {           
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubConco");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCInGST");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SC_IncomingGST_Load(object sender, EventArgs e)
        {
            if (MdlAuto.ScInComing == 1)
            {
                this.Text = "SC Incoming GST";
                label1.Visible = true;
                label2.Visible = false;
            }
            else if (MdlAuto.ScInComing == 2)
            {
                this.Text = "SC Outward GST";
                label1.Visible = false;
                label2.Visible = true;
            }
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtGrnNo.Clear();
            FlxGrdIn.DataSource = null;
        }

        
    }
}
