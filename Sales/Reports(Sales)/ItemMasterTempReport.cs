using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;
using System.IO;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class ItemMasterTempReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public ItemMasterTempReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            c1FlexGridClassic1.Rows = 1;
            TxtPartID.Clear();
            TxtStatus.Clear();
         
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGridClassic1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGridClassic1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGridClassic1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd1 a,Tbl_Location  b where a.LocationCode=b.LocationCode and a.accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PartID":
                        string string4 = "";
                        if (TxtStatus.Text != "")
                        {
                            string4 = " Select Distinct b.Project From Tbl_ItemMasterTempHD A,Tbl_ItemMasterTempDt b,[Tbl_EditDt] C Where a.Sino = b.Sino  and c.PartCode=b.PartID and b.Status='" + TxtStatus .Text + "'";
                        }
                        else
                        {
                             string4 = " Select Distinct b.Project From Tbl_ItemMasterTempHD A,Tbl_ItemMasterTempDt b,[Tbl_EditDt] C Where a.Sino = b.Sino  and c.PartCode=b.PartID";
                        }
                            //if (TxtLocationCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            //}

                            //if (CmbInvType.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "b.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            //}
                            //if (TxtProdCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            //}
                            //if (TxtInvoiceNo.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "b.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            //}
                        SW.SWComSearch(string4, "PartID", "b.Project", "", this, "where", "", "Project", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    case "Status":
                            string Str = "";
                            if (TxtPartID.Text != "")
                            {
                                Str = "select Distinct b.Status from  Tbl_ItemMasterTempHD A,Tbl_ItemMasterTempDt b,[Tbl_EditDt] C Where a.Sino = b.Sino  and c.PartCode=b.PartID and b.Project='" + TxtPartID.Text + "'";
                            }
                            else
                            {
                                Str = "select Distinct b.Status from  Tbl_ItemMasterTempHD A,Tbl_ItemMasterTempDt b,[Tbl_EditDt] C Where a.Sino = b.Sino  and c.PartCode=b.PartID ";
                            }
                            SW.SWComSearch(Str, "Status", "b.Status", "", this, "where", "", "Status", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "PartID":
                        TxtPartID.Text = FrmView.listvar;
                     
                        break;

                    case "Status":
                        TxtStatus.Text = FrmView.listvar;

                        break;
                   
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LOADDATAINVOICE()
        {
            Cursor.Current = Cursors.WaitCursor;
            c1FlexGridClassic1.Cols = 1;
            c1FlexGridClassic1.Cols = 32;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows = 1;
            c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
            c1FlexGridClassic1.FixedRows = 2;
             
            
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = "Project No";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = "Unit No";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = "Part ID";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2] = "Drawing No";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = "Part Name_ENG";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] = "Japanese Material";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = "Indian Material ENG";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = "Qty";

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 7] = "HT 1";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 8] = "HT 2";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 9] = "Scope";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 10] = "Priority";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 11] = "Design Remark";

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 12] = "Mfg Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 13] = "Vendor Tol Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 14] = "Laser Cut Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 15] = "DXF File";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 16] = "Material Cut Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 17] = "Rough Machining Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 18] = "Fab Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 19] = "HT Rough Drg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 20] = "Semi Finish Dwg.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 21] = "Wire Cut";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 22] = "3D";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 23] = "Trial";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 24] = "NPD";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 25] = "Reverse Engg. Drg.";

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 26] = "Raw Material Weight";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 27] = "Finished weight  Per Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 28] = "Release Date";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 29] = "Emp. No";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 30] = "Status";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 31] = "Release Remark";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 29] = "Finished Weight Toltal Qty";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 30] = "Release Date";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 31] = "Emp. No.";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 32] = "Status";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 33] = "Release Remark";
            c1FlexGridClassic1.Rows += 1;
            //DataTable IC = new DataTable();
            //IC = BL.SelectItemMasterTemplateReport(TxtPartID.Text, "", "Process");
            //if (IC.Rows.Count > 0)
            //{
                
            //}

            //Header
            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, c1FlexGridClassic1.Cols - 1, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, 11, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 12, 0, 22, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 23, 0, 24, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 25, 0, 28, TextAlignEnum.CenterCenter);

            //Header
            string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("kusa") + ".png";
            //this.c1FlexGridClassic1.SetCellImage(0, 0, Image.FromFile(ImageLocation));
            c1FlexGridClassic1.set_MergeCol(0, true);
            c1FlexGridClassic1.set_MergeRow(0, true);
            c1FlexGridClassic1.set_MergeCol(1, true);
            c1FlexGridClassic1.set_MergeRow(1, true);

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, 11, "DESIGN");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 12, 0, 24, "PRODUCTION");   
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 25, 0, 31, "RELEASE");

            
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 0, 11, Color.SkyBlue);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 12, 0, 24, Color.Orange);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 25, 0, 31, Color.SeaGreen);


            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, 11, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 12, 0, 24, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 25, 0, 31, true);

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, c1FlexGridClassic1.Cols - 1, true);
            DataTable IC = new DataTable();
            IC = BL.SelectItemMasterTemplateReport(TxtPartID.Text, TxtStatus.Text, "Process");
            DataTable DTL = new DataTable();
            DTL = BL.SelectItemMasterTemplateReport(TxtPartID.Text, TxtStatus.Text, "LinkProcess");
            
            if (IC.Rows.Count > 0)
            {
                for (int i = 0; i < IC.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  0] = IC.Rows[i]["Project"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  1] = IC.Rows[i]["PartID"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  2] = IC.Rows[i]["DN"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  3] = IC.Rows[i]["PartName"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  4] = IC.Rows[i]["JapMat"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  5] = IC.Rows[i]["IndMatEng"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  6] = IC.Rows[i]["TotPartQty"].ToString();
                                                                     
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 9] = IC.Rows[i]["FM"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 10] = IC.Rows[i]["Priority"].ToString();

                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 26] = IC.Rows[i]["RawmatWght"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 27] = IC.Rows[i]["ToTRawMat"].ToString();
                   

                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 29] = IC.Rows[i]["UserId"].ToString();
                    if (IC.Rows[i]["Status"].ToString() == "Hold")
                    {

                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols-1, Color.Orange);
                    }
                    if (IC.Rows[i]["Status"].ToString() == "Released")
                    {

                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Gray);
                    }
                    if (IC.Rows[i]["Status"].ToString() == "New")
                    {

                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Green);
                    }
                    if (IC.Rows[i]["Status"].ToString() == "Cancelled")
                    {

                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Red);
                    }
                    if (IC.Rows[i]["Status"].ToString() == "Revised")
                    {
                    
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Yellow);
                    }
                    //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = "";


                    for (int m = 12; m < c1FlexGridClassic1.Cols; m++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        var Results = from Row in DTL.AsEnumerable()
                                      where

                                      Row.Field<String>("TypeOfDrawing") == Convert.ToString(c1FlexGridClassic1[1, m])
                                      && Row.Field<string>("PartID") == IC.Rows[i]["PartID"].ToString()
                                      select Row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            //this.c1FlexGridClassic1.SetCellImage(c1FlexGridClassic1.Rows - 2, m, Image.FromFile(ImageLocation));
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Found.Rows[0]["cOUNT"];
                            if (!String.IsNullOrEmpty(Found.Rows[0]["ReleaseDate"].ToString()))
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = Convert.ToDateTime(Found.Rows[0]["ReleaseDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = "";
                            }
                          //  c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Convert.ToString(Found.Rows[0]["Remarks"]);
                            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Convert.ToString(Found.Rows[0]["Remarks"]);
                            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = Convert.ToString(Found.Rows[0]["ReleaseDate"]);
                        }
                        
                    }

                }
                c1FlexGridClassic1.AutoSizeCols();
                c1FlexGridClassic1.AllowSorting = AllowSortingEnum.None;
            }
        }

        private void InvoiceCostingReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LOADDATAINVOICE();
        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("PartID");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemMasterTemplateReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartID");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemMasterTemplateReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartID");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStatus_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Status");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemMasterTemplateReport");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStatus_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Status");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemMasterTemplateReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Status");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
    }
}
