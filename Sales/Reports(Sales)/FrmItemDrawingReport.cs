using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmItemDrawingReport : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        DataTable DtData1 = new DataTable();
        public static string Supplier = "";
        public static string SupplierName = "";
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        string Approve = "";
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
        public FrmItemDrawingReport()
        {
            InitializeComponent();
        }
        private void LoadReport()
        {



            GrdCom.BringToFront();

            GrdCom.Rows.Count = 1;

                //if (txtItemCode.Text == "")
                //{
                //    MessageBox.Show("Item Code Should Be Must");
                //    return;
                //}
                
                
                DataTable dt = new DataTable();
                DataTable Dt1 = new DataTable();
              
                DataTable Dt2 = new DataTable();
                dt = BL.ItemDrawingReport(MdlAuto.StrAccYear, TxtEntryNo.Text, txtItemCode.Text,"", "ItemDrawing");
                if (dt.Rows.Count > 0)
                {


                    GrdCom.Rows.Count = 1;
                    GrdCom.Rows.Fixed = 3;
                    GrdCom.Cols.Count = 8;                 

                    GrdCom[0, 0] = "SI NO";
                    GrdCom[0, 1] = "Part ID";
                    GrdCom[0, 2] = "Part Name";
                    GrdCom[0, 3] = "Material Code";
                    GrdCom[0, 4] = "Drawing";
           
                    
                    GrdCom.Cols[0].Width = 50;
                    GrdCom.Cols[1].Width = 150;
                    GrdCom.Cols[2].Width = 200;
                    GrdCom.Cols[3].Width = 250;
                    GrdCom.Cols[4].Width = 150;
                     //GrdCom.Cols[4].
                   


                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCom.Rows.Add();
                        GrdCom[GrdCom.Rows.Count - 1, 1] = dt.Rows[i]["PartId"].ToString();
                        GrdCom[GrdCom.Rows.Count - 1, 2] = dt.Rows[i]["PartName"].ToString(); 
                        GrdCom[GrdCom.Rows.Count - 1, 3] = dt.Rows[i]["MatCode"].ToString();
                        //FlexGrdCustEnquiry.Cols[7].Editor = this.CmpType;
                        //DataGridViewButtonColumn
                        GrdCom[GrdCom.Rows.Count - 1, 4] = "Click Here";
                    }               
                }
                SW.SWRowHeaderNocomp(GrdCom);
         

            
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ITEMDrawingEntryNo":

                    SW.SWComSearch("PurchaseCallsearch", "ITEMDrawingEntryNo", "ITEMDrawingEntryNo", MdlAuto.StrAccYear, txtItemCode.Text, "", "", "", "", "", "", "");
                    break;

                case "ITEMDrawingFGCode":

                    SW.SWComSearch("PurchaseCallsearch", "ITEMDrawingFGCode", "ITEMDrawingFGCode", MdlAuto.StrAccYear, TxtEntryNo.Text, "", "", "", "", "", "", "");

                    break;
               

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "ITEMDrawingEntryNo":
                    TxtEntryNo.Text = FrmViewNew.listvar;
                    
                    break;

                case "ITEMDrawingFGCode":
                    txtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }
        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
           
                        Callsearch("ITEMDrawingFGCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDrawingReport");
                        FrmV.ShowDialog(this);
                  

                
            
           
        }

        private void txtVendorName_DoubleClick(object sender, EventArgs e)
        {
            
                    

                 
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           
                LoadReport();
            
            
        }

        private void CmbCom_SelectedIndexChanged(object sender, EventArgs e)
        {
           
                //GrdCom.BringToFront();
                //GridTrade.SendToBack();
                //GrdCom.Rows.Count = 0;
                //GrdCom.Rows.Count = 1;
                


        }

        private void FrmComponentVsSupplier_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Item Drawing Report");
            GrdCom.BringToFront();
            GrdCom.Rows.Count = 1;
            GrdCom.Cols[4].Editor = this.button1;

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
               
                    GrdCom.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCom.PrintParameters.PrintDocument;
                pd.DefaultPageSettings.Landscape = true;
                Margins m = pd.DefaultPageSettings.Margins;
                m.Left = 25;
                m.Right = 25;
                m.Top = 25;
                m.Bottom = 25;
                GrdCom.PrintGrid("Subtotals",
                    PrintGridFlags.ShowPreviewDialog |
                    PrintGridFlags.FitToPage);
            
           
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdCom.Rows.Count = 0;
            GrdCom.Rows.Count = 1;
            TxtEntryNo.Clear();
            txtItemCode.Clear();
            TxtItemName.Clear();
           
              
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            LblF12.Visible = true;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            LblF12.Visible = false;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ITEMDrawingFGCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDrawingReport");
                            FrmV.ShowDialog(this);
                        }
                       

               
        }
       
        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }
         
        private void txtVendorName_Enter(object sender, EventArgs e)
        {
            
        }

        private void txtVendorName_Leave(object sender, EventArgs e)
        {
           
        }
        
        private void txtVendorName_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void txtVendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            

          
        }

        private void TxtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ITEMDrawingEntryNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDrawingReport");
            FrmV.ShowDialog(this);
        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ITEMDrawingEntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemDrawingReport");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GridTrade_KeyDown(object sender, KeyEventArgs e)
        {
            int SelectedRow = GrdCom.Row;
            if (GrdCom.ColSel == 4)
            {
                innpanel.Visible = true;
                innpanel.BringToFront();
                txtInnPartId.Text = Convert.ToString(GrdCom[SelectedRow, 1]);
                txtInnPartName.Text = Convert.ToString(GrdCom[SelectedRow, 3]);
               
                if (FlexDwgExcel.Rows.Count == 1)
                {
                    FlexDwgExcel.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 2;
                }

                DataTable dt1 = new DataTable();
                dt1 = BL.ItemDrawingReport(MdlAuto.StrAccYear, TxtEntryNo.Text, Convert.ToString(GrdCom[SelectedRow, 1]), Convert.ToString(GrdCom[SelectedRow, 3]), "ItemDrawingUpload");
                //if (dt1.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt1.Rows.Count; i++)
                //    {
                //        GrdCom.Rows.Add();
                //        GrdCom[GrdCom.Rows.Count - 1, 1] = dt1.Rows[i]["PartId"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 2] = dt1.Rows[i]["PartName"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 3] = dt1.Rows[i]["MatCode"].ToString();

                //    }
                //}
                int row = dt1.Rows.Count;
                if (row > 0)
                {
                    
                        FlexDwgExcel.Cols[6].Visible = false;
                    
                    DtData1 = dt1.Copy();
                }
                SW.SWRowHeaderNocomp(GrdCom);

            }
        }

        private void GrdCom_KeyDown(object sender, KeyEventArgs e)
        
        {
            int SelectedRow = GrdCom.Row;
            if (GrdCom.ColSel == 4)
            {
                innpanel.Visible = true;
                innpanel.BringToFront();
                txtInnPartId.Text = Convert.ToString(GrdCom[SelectedRow, 1]);
                txtInnPartName.Text = Convert.ToString(GrdCom[SelectedRow, 3]);

                if (FlexDwgExcel.Rows.Count == 1)
                {
                    FlexDwgExcel.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 2;
                }
                FlexDwgExcel.Rows.Count = 1;
                DataTable dt1 = new DataTable();
                dt1 = BL.ItemDrawingReport(MdlAuto.StrAccYear, TxtEntryNo.Text, Convert.ToString(GrdCom[SelectedRow, 1]), Convert.ToString(GrdCom[SelectedRow, 3]), "ItemDrawingUpload");
                //if (dt1.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt1.Rows.Count; i++)
                //    {
                //        GrdCom.Rows.Add();
                //        GrdCom[GrdCom.Rows.Count - 1, 1] = dt1.Rows[i]["PartId"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 2] = dt1.Rows[i]["PartName"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 3] = dt1.Rows[i]["MatCode"].ToString();

                //    }
                //}
                int row = dt1.Rows.Count;
                if (row > 0)
                {

                   

                    DtData1 = dt1.Copy();

                     for (int i = 0; i < dt1.Rows.Count; i++)
                     {
                         FlexDwgExcel.Rows.Add();
                         FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = dt1.Rows[i]["DrawingNo"].ToString();
                         FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = dt1.Rows[i]["MaxRevNo"].ToString();

                         if (!String.IsNullOrEmpty(dt1.Rows[i]["ReleaseDate"].ToString()))
                         {
                             FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(dt1.Rows[i]["ReleaseDate"]).ToString("dd/MM/yyyy");
                         }
                         else
                         {
                             FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = "";
                         }

                         //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(dt1.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                         //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = dt1.Rows[i]["DrawingOwner"].ToString();
                         FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = dt1.Rows[i]["TypeOfDrawing"].ToString();
                         FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = dt1.Rows[i]["Release"].ToString();
                         FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = dt1.Rows[i]["Filepath"].ToString();

                     }
                     FlexDwgExcel.Cols[6].Visible = false;
                }
                SW.SWRowHeaderNocomp(GrdCom);

            }
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            if (FlexDwgExcel.ColSel == 7)
            {
                int selectedRow = FlexDwgExcel.Row;

                if (Convert.ToString(FlexDwgExcel[selectedRow, 8]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                }

            }
        }

        private void btn2cancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Item Drawing Report");
            innpanel.Visible = false;
            GrdCom.Visible = true;
        }

        private void btnok_Click(object sender, EventArgs e)
        {
            innpanel.Visible = false;
            innpanel.SendToBack();
            GrdCom.Visible = true;
            SW.SetFunctionalrights("Tool Maintenance", "Item Drawing Report");
        }

        private void GrdCom_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdCom.Cols[4].Editor = this.button1;
        }

        private void GrdCom_Click(object sender, EventArgs e)
        {
            int SelectedRow = GrdCom.Row;
            if (GrdCom.ColSel == 4)
            {
                innpanel.Visible = true;
                innpanel.BringToFront();
                txtInnPartId.Text = Convert.ToString(GrdCom[SelectedRow, 1]);
                txtInnPartName.Text = Convert.ToString(GrdCom[SelectedRow, 3]);

                if (FlexDwgExcel.Rows.Count == 1)
                {
                    FlexDwgExcel.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 2;
                }
                FlexDwgExcel.Rows.Count = 1;
                DataTable dt1 = new DataTable();
                dt1 = BL.ItemDrawingReport(MdlAuto.StrAccYear, TxtEntryNo.Text, Convert.ToString(GrdCom[SelectedRow, 1]), Convert.ToString(GrdCom[SelectedRow, 3]), "ItemDrawingUpload");
                //if (dt1.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt1.Rows.Count; i++)
                //    {
                //        GrdCom.Rows.Add();
                //        GrdCom[GrdCom.Rows.Count - 1, 1] = dt1.Rows[i]["PartId"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 2] = dt1.Rows[i]["PartName"].ToString();
                //        GrdCom[GrdCom.Rows.Count - 1, 3] = dt1.Rows[i]["MatCode"].ToString();

                //    }
                //}
                int row = dt1.Rows.Count;
                if (row > 0)
                {



                    DtData1 = dt1.Copy();

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlexDwgExcel.Rows.Add();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = dt1.Rows[i]["DrawingNo"].ToString();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = dt1.Rows[i]["MaxRevNo"].ToString();

                        if (!String.IsNullOrEmpty(dt1.Rows[i]["ReleaseDate"].ToString()))
                        {
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(dt1.Rows[i]["ReleaseDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = "";
                        }

                        //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(dt1.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                        //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = dt1.Rows[i]["DrawingOwner"].ToString();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = dt1.Rows[i]["TypeOfDrawing"].ToString();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = dt1.Rows[i]["Release"].ToString();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = dt1.Rows[i]["Filepath"].ToString();

                    }
                    FlexDwgExcel.Cols[6].Visible = false;
                }
                SW.SWRowHeaderNocomp(GrdCom);

            }
        }

        

       
    }
}
