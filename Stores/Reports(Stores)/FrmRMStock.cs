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
    public partial class FrmRMStock : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmRMStock()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "RM Stock");
            DTP5.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP6.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            dt.Rows.Clear();
            c1FlexGridClassic1.Rows = 1;
            TxtPartID.Clear();
            TxtStatus.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
         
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
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a where 1=1", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select distinct a.ItemCode,a.ItemName from Tbl_ItemHd a where MainGroup='RM'", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "Location":
                        TxtPartID.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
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
            c1FlexGridClassic1.Cols = 14;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows = 1;
            c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
            c1FlexGridClassic1.FixedRows = 2;


            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = "SL.NO.";
            //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = "Unit No";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = "Material Decription";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2] = "Open Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = "GRNInward Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] = "Inward Value";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = "Grn Short Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = "Subcont Return Qty";

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 7] = "Inhouse Return Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 8] = "Purchase Return Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 9] = "SubCont.Issue Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 10] = "InHouse Issue. Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 11] = "Close Qty";

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 12] = "Rate";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 13] = "Amount";
            
            c1FlexGridClassic1.Rows += 1;
           

            //Header
            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, c1FlexGridClassic1.Cols - 1, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0,1, 0, 1, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 2, 0, 2, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 3, 0, 7, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 8, 0, 10, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 11, 0, 13, TextAlignEnum.CenterCenter);

        //    //Header
            string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("kusa") + ".png";
            //this.c1FlexGridClassic1.SetCellImage(0, 0, Image.FromFile(ImageLocation));
            c1FlexGridClassic1.set_MergeCol(0, true);
            c1FlexGridClassic1.set_MergeRow(0, true);
            c1FlexGridClassic1.set_MergeCol(1, true);
            c1FlexGridClassic1.set_MergeRow(1, true);

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, 1, "RAW MATERIAL STOCK STATUS");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 2, 0, 2, "OPEN");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 3, 0, 7, "STOCK IN");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 8, 0, 10, "STOCK OUT");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 11, 0, 13, "CLOSE");


            dt = BL.RMStockNew(TxtPartID.Text, TxtItemCode.Text, DTP5.Text, DTP6.Text, "RM",MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 0] = dt.Rows[i]["RowNumber"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 1] = dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 2] = dt.Rows[i]["OpenQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 3] = dt.Rows[i]["GRNInwardQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 4] = dt.Rows[i]["InwardValue"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 5] = dt.Rows[i]["GRNShortQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 6] = dt.Rows[i]["SubConRetQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 7] = dt.Rows[i]["InhouseRetQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 8] = dt.Rows[i]["PurchaseRetQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 9] = dt.Rows[i]["SubConIssQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 10] = dt.Rows[i]["InHouseIssQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 11] = dt.Rows[i]["CloseQty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 12] = dt.Rows[i]["Rate"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 13] = dt.Rows[i]["Amount"].ToString();
        
                }
            }
            //Total
            //c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = "GRAND TOTAL";
            for (int i = 2; i < c1FlexGridClassic1.Cols; i++)
            {
                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, i] = c1FlexGridClassic1.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, c1FlexGridClassic1.Rows - 1, i);
            }

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.DarkGray);
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, c1FlexGridClassic1.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            c1FlexGridClassic1.AutoSizeCols();
            c1FlexGridClassic1.AllowSorting = AllowSortingEnum.None;

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 1, 13, Color.SkyBlue);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 0, c1FlexGridClassic1.Rows - 1, 13, Color.SeaGreen);

            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 25, 0, 31, Color.SeaGreen);


            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, 11, true);
            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 12, 0, 24, true);
            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 25, 0, 31, true);

            //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, c1FlexGridClassic1.Cols - 1, true);
            //DataTable IC = new DataTable();
            //IC = BL.SelectFrmRMStock(TxtPartID.Text, TxtStatus.Text, "Process");
            //DataTable DTL = new DataTable();
            //DTL = BL.SelectFrmRMStock(TxtPartID.Text, TxtStatus.Text, "LinkProcess");
            
            //if (IC.Rows.Count > 0)
            //{
            //    for (int i = 0; i < IC.Rows.Count; i++)
            //    {
            //        c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  0] = IC.Rows[i]["Project"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  1] = IC.Rows[i]["PartID"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  2] = IC.Rows[i]["DN"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  3] = IC.Rows[i]["PartName"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  4] = IC.Rows[i]["JapMat"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  5] = IC.Rows[i]["IndMatEng"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2,  6] = IC.Rows[i]["TotPartQty"].ToString();
                                                                     
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 9] = IC.Rows[i]["FM"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 10] = IC.Rows[i]["Priority"].ToString();

            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 26] = IC.Rows[i]["RawmatWght"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 27] = IC.Rows[i]["ToTRawMat"].ToString();
                   

            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 29] = IC.Rows[i]["UserId"].ToString();
            //        if (IC.Rows[i]["Status"].ToString() == "Hold")
            //        {

            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
            //            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols-1, Color.Orange);
            //        }
            //        if (IC.Rows[i]["Status"].ToString() == "Released")
            //        {

            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
            //            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Gray);
            //        }
            //        if (IC.Rows[i]["Status"].ToString() == "New")
            //        {

            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
            //            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Green);
            //        }
            //        if (IC.Rows[i]["Status"].ToString() == "Cancelled")
            //        {

            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
            //            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Red);
            //        }
            //        if (IC.Rows[i]["Status"].ToString() == "Revised")
            //        {
                    
            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = IC.Rows[i]["Status"].ToString();
            //            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 2, 1, c1FlexGridClassic1.Rows - 2, c1FlexGridClassic1.Cols - 1, Color.Yellow);
            //        }
            //        //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = "";


            //        for (int m = 12; m < c1FlexGridClassic1.Cols; m++)
            //        {
            //            Cursor.Current = Cursors.WaitCursor;
            //            var Results = from Row in DTL.AsEnumerable()
            //                          where

            //                          Row.Field<String>("TypeOfDrawing") == Convert.ToString(c1FlexGridClassic1[1, m])
            //                          && Row.Field<string>("PartID") == IC.Rows[i]["PartID"].ToString()
            //                          select Row;
            //            DataTable Found = new DataTable();
            //            if (Results.Any())
            //            {
            //                Found = Results.CopyToDataTable();
            //            }
            //            if (Found.Rows.Count > 0)
            //            {
            //                //this.c1FlexGridClassic1.SetCellImage(c1FlexGridClassic1.Rows - 2, m, Image.FromFile(ImageLocation));
            //                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Found.Rows[0]["cOUNT"];
            //                if (!String.IsNullOrEmpty(Found.Rows[0]["ReleaseDate"].ToString()))
            //                {
            //                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = Convert.ToDateTime(Found.Rows[0]["ReleaseDate"]).ToString("dd/MM/yyyy");
            //                }
            //                else
            //                {
            //                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 28] = "";
            //                }
            //              //  c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Convert.ToString(Found.Rows[0]["Remarks"]);
            //                //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, m] = Convert.ToString(Found.Rows[0]["Remarks"]);
            //                //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 2, 30] = Convert.ToString(Found.Rows[0]["ReleaseDate"]);
            //            }
                        
            //        }

            //    }
              
            //}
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

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }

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
                if (TxtPartID.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }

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
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtPartID.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Empty");
                    }
                }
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
                if (TxtPartID.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmRMStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRMStock_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "RM Stock");
            DTP5.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP6.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtPartID.Clear();
            TxtStatus.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
        }

      
    }
}
