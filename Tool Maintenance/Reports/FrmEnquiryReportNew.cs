using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmEnquiryReportNew : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String StrErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;
        public FrmEnquiryReportNew()
        {
            InitializeComponent();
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "FPRWONO":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FPRWONO", "FPRWONO", TxtMould.Text, "", "", "", "", "", "", "", "");
                    break;

                case "FPRMOULD":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FPRMOULD", "FPRMOULD", TxtWoNo.Text, "", "", "", "", "", "", "", "");
                    break;            

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "FPRWONO":
                    TxtWoNo.Text = FrmViewNew.listvar;                 
                   
                    break;

                case "FPRMOULD":
              
                    TxtMould.Text = FrmViewNew.listvar;
                    txtMouldName.Text = FrmViewNew.ListSubVar;

                    break;
            }
        }
        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FPRWONO");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FPRWONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
              DataTable dt = new DataTable();
              dt = BL.EnquirynewReport("ConctactPerson", TxtWoNo.Text, TxtMould.Text);
              DataTable dt1 = new DataTable();
              DataTable dt2 = new DataTable();
              dt1 = BL.EnquirynewReport("Enquiry", TxtWoNo.Text, TxtMould.Text);
        
              GrdToolPrdSumm.AllowMerging = AllowMergingEnum.Free;
              GrdToolPrdSumm.Rows = 2;
              GrdToolPrdSumm.FixedRows = 2;
              GrdToolPrdSumm.Cols = 0;
              if (dt.Rows.Count > 0)
              {                  
                  for (int j = 0; j < dt.Rows.Count; j++)
                  {
                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["ContactPerson"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = "Enquiry";

                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["ContactPerson"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = "Customer";

                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["ContactPerson"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = "DueDate";

                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["ContactPerson"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = "Aging";
                      if (j % 2 == 0)
                      {
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, GrdToolPrdSumm.Cols - 4, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, true);
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, GrdToolPrdSumm.Cols - 4, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.LightBlue);
                     
                      }
                      else
                      {
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, GrdToolPrdSumm.Cols - 4, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, true);
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, GrdToolPrdSumm.Cols - 4, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.LightPink);
     
                      }
                  }
              }
              
              GrdToolPrdSumm.set_MergeRow(0, true);
              DataTable dt3 = new DataTable();
              int ic = 0;
              dt3 = BL.EnquirynewReport("Enquirycount", TxtWoNo.Text, TxtMould.Text);
              if (dt3.Rows.Count > 0)
              {
                  ic = Convert.ToInt32(dt3.Rows[0]["RCount"]);
              }
              GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + ic;
              for (int col3 = 4; col3 < GrdToolPrdSumm.Cols+1; col3++)
              {
                  if ((col3 % 4) == 0)
                  {
                      dt2 = BL.EnquirynewReport("Enquiry1", TxtWoNo.Text, Convert.ToString(GrdToolPrdSumm[0, col3-1]));
                      if (dt2.Rows.Count > 0)
                      {
                          for (int j = 0; j < dt2.Rows.Count; j++)
                           {
                               GrdToolPrdSumm[j + 2, col3 - 4] = dt2.Rows[j]["Enquiry"].ToString();
                               GrdToolPrdSumm[j + 2, col3 - 3] = dt2.Rows[j]["Customer"].ToString();
                               GrdToolPrdSumm[j + 2, col3 - 2] = Convert.ToDateTime(dt2.Rows[j]["DueDate"]).ToString("dd/MM/yyyy");

                               if (Convert.ToInt32(dt2.Rows[j]["Aging"].ToString()) > 0)
                               {
                                   GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, j + 2, col3 - 4, j + 2, col3 - 1, Color.Red);
                                   GrdToolPrdSumm[j + 2, col3 - 1] = dt2.Rows[j]["Aging"].ToString();
                               }
                               else
                               {
                                   GrdToolPrdSumm[j + 2, col3 - 1] = "0";
                               }

                               if (dt2.Rows[j]["ClarificationRemarks"].ToString() != "")
                               {
                                   GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, j + 2, col3 - 4, j + 2, col3 - 1, Color.Orange);
                               }

                           }
                         
                      }

                  }
                  GrdToolPrdSumm.AutoSizeCols();
                  //var Resultscol3 = from row in dt1.AsEnumerable()
                  //                  where ((row.Field<string>("AccountCode") == Convert.ToString(GrdPLA[GrdPLA.Rows - 1, 0])) && (row.Field<string>("BussinessDivCode") == Convert.ToString(GrdPLA[0, col3])) && ("Amount" == Convert.ToString(GrdPLA[2, col3])))
                  //                  select row;
                  //DataTable Foundcol3 = new DataTable();
                  //if (Resultscol3.Any())
                  //{
                  //    Foundcol3 = Resultscol3.CopyToDataTable();
                  //}
                  ////  SelectData = BL.RotationalShift(Convert.ToString(GrdSummary[i, 1]), "", "", "", Convert.ToString(GrdSummary[1, j]), "", "", "BtnProcess");
                  //if (Foundcol3.Rows.Count > 0)
                  //{
                  //    GrdPLA[GrdPLA.Rows - 1, col3] = Foundcol3.Rows[0]["Amount"].ToString();
                  //    //String SS = ((Convert.ToDouble(Found1.Rows[0]["Amount"].ToString()) / GrossInCome) * 100).ToString("F2");
                  //    //GrdPLA[GrdPLA.Rows - 1, m + 1] = SS;

                  //}
                  //else
                  //{
                  //    GrdPLA[GrdPLA.Rows - 1, col3] = "";
                  //}
              }


          //  GrdToolPrdSumm.Cols = 1;
            //if (dt1.Rows.Count > 0)
            //{
            //    for (int j = 0; j < dt1.Rows.Count; j++)
            //    {
            //        GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
            //        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 0] = j + 1;

            //        var Results3 = from row in dt.AsEnumerable()
            //                       where ((row.Field<string>("ContactPerson") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1])))
            //                       select row;
            //        DataTable Found1 = new DataTable();
            //        if (Results3.Any())
            //        {
            //            Found1 = Results3.CopyToDataTable();
            //        }
            //        if (Found1.Rows.Count > 0)
            //        {
            //        }
            //    }}
            //}


              ////GrdToolPrdSumm[0, 0] = "SL NO.";    
              ////GrdToolPrdSumm[0, 1] = "Internal WoNo";
              ////GrdToolPrdSumm[0, 2] = "Internal WoDate";
              ////GrdToolPrdSumm[0, 3] = "Customer Code";
              ////GrdToolPrdSumm[0, 4] = "Customer Name";
              ////GrdToolPrdSumm[0, 5] = "Mould No";
              ////GrdToolPrdSumm[0, 6] = "Mould Name";
              ////GrdToolPrdSumm[0, 7] = "Item Code";
              ////GrdToolPrdSumm[0, 8] = "Item Name";
              ////GrdToolPrdSumm[0, 9] = "Operation Code";
              ////GrdToolPrdSumm[0, 10] = "Operation Name";
              ////GrdToolPrdSumm[0, 11] = "Location Code";
              ////GrdToolPrdSumm[0, 12] = "Inprocess";
              ////GrdToolPrdSumm[0, 13] = "First Operation";

              ////if (dt.Rows.Count > 0)
              ////{
              ////    for (int j = 0; j < dt.Rows.Count; j++)
              ////    {
              ////        GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 0] = j + 1;
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1] = dt.Rows[j]["InternalWoNo"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 2] = Convert.ToDateTime(dt.Rows[j]["InternalWoDate"]).ToString("dd/MM/yyyy");
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 3] = dt.Rows[j]["CustomerCode"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 4] = dt.Rows[j]["CustomerName"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 5] = dt.Rows[j]["MouldNo"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 6] = dt.Rows[j]["MouldName"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 7] = dt.Rows[j]["ItemCode"].ToString();
              ////        GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 8] = dt.Rows[j]["ItemName"].ToString();
              ////        //GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, true);
              ////        GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.LightBlue);
              ////      //  GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.Black);
              ////            var Results3 = from row in dt1.AsEnumerable()
              ////                           where ((row.Field<string>("InternalWoNo") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1]))
              ////                           && (row.Field<string>("MouldNo") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 5]))
              ////                           && (row.Field<string>("ItemCode") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 7])))
              ////                           select row;
              ////            DataTable Found1 = new DataTable();
              ////            if (Results3.Any())
              ////            {
              ////                Found1 = Results3.CopyToDataTable();
              ////            }
              ////            if (Found1.Rows.Count > 0)
              ////            {
              ////                for (int k = 0; k < Found1.Rows.Count; k++)
              ////                {
              ////                    GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
              ////                    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 9] = Found1.Rows[k]["OperationCode"].ToString();
              ////                    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 10] = Found1.Rows[k]["OperationName"].ToString();
              ////                    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 11] = Found1.Rows[k]["LocationCode"].ToString();
              ////                    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 12] = Found1.Rows[k]["Inprocess"].ToString();
              ////                    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 13] = Found1.Rows[k]["FirstOpeartion"].ToString();
              ////                    // String SS = ((Convert.ToDouble(Found1.Rows[0]["Amount"].ToString()) / GrossInCome) * 100).ToString("F2");
              ////                    // GrdPLA[GrdPLA.Rows - 1, m + 1] = SS;
              ////                }
              ////            }
              ////            //else
              ////            //{
              ////            //    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, m] = "";
              ////            //}
              ////            //}

              ////            GrdToolPrdSumm.AutoSizeCols();
              ////        }
               
              ////}
           
             
        }

        private void TxtWoNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FPRWONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtMould_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FPRMOULD");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
            FrmV.ShowDialog(this);
        }

        private void TxtMould_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FPRMOULD");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtMould_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FPRMOULD");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdToolPrdSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmToolFlowprocessReport_Load(object sender, EventArgs e)
        {
            //SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process Report");
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdToolPrdSumm.Rows = 1;
        }
    }
}
