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
    public partial class FrmToolBomReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String StrErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;
        public FrmToolBomReport()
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
                    SW.SWComSearch("T002_ToolBomCallSearch", "FPRWONOBOM", "FPRWONO", TxtMould.Text, "", "", "", "", "", "", "", "");
                    break;

                case "FPRMOULD":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FPRMOULDBOM", "FPRMOULD", TxtWoNo.Text, "", "", "", "", "", "", "", "");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBomReport");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FPRWONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBomReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
            SW.SetFunctionalrights("Tool Maintenance", "Tool Bom Report");
            DataSet DS = new DataSet();
              DS = BL.ToolBOMReport("Level1", TxtWoNo.Text, TxtMould.Text);
              //DataTable dt1 = new DataTable();
              //dt1 = BL.ToolBOMReport("Level2", TxtWoNo.Text, TxtMould.Text);
        
              GrdToolPrdSumm.AllowMerging = AllowMergingEnum.Free;
              GrdToolPrdSumm.Rows = 1;
              GrdToolPrdSumm.FixedRows = 1;
              GrdToolPrdSumm.FrozenCols = 3;
              GrdToolPrdSumm.Cols = 15;

              GrdToolPrdSumm[0, 0] = "SL NO.";
              GrdToolPrdSumm[0, 1] = "Location Code";
              GrdToolPrdSumm[0, 2] = "Internal WoNo";
              GrdToolPrdSumm[0, 3] = "Internal WoDate";
              GrdToolPrdSumm[0, 4] = "FG Itemcode";
              GrdToolPrdSumm[0, 5] = "FG ItemName";
              GrdToolPrdSumm[0, 6] = "Quantity";
              GrdToolPrdSumm[0, 7] = "Item Code";
              GrdToolPrdSumm[0, 8] = "Item Name";
              GrdToolPrdSumm[0, 9] = "QtyinNos";
              GrdToolPrdSumm[0, 10] = "TotalQty";
              GrdToolPrdSumm[0, 11] = "Material Code";
              GrdToolPrdSumm[0, 12] = "Material Name";
              GrdToolPrdSumm[0, 13] = "QtyinNos";
              GrdToolPrdSumm[0, 14] = "TotalQty";


              if (DS.Tables[0].Rows.Count > 0)
              {
                  for (int j = 0; j < DS.Tables[0].Rows.Count; j++)
                  {

                      Cursor.Current = Cursors.WaitCursor;
                      GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;

                      GrdToolPrdSumm.set_IsSubtotal(GrdToolPrdSumm.Rows - 1, true);
                      GrdToolPrdSumm.set_RowOutlineLevel(GrdToolPrdSumm.Rows - 1, 0);
                     // GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 0] = j + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1] = DS.Tables[0].Rows[j]["Location"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 2] = DS.Tables[0].Rows[j]["InternalWoNo"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 3] = Convert.ToDateTime(DS.Tables[0].Rows[j]["InternalWoDate"]).ToString("dd/MM/yyyy");
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 4] = DS.Tables[0].Rows[j]["InternalItemCode"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 5] = DS.Tables[0].Rows[j]["InternalItemName"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 6] = DS.Tables[0].Rows[j]["Quantity"].ToString();
                      if (DS.Tables[1].Rows.Count > 0)
                      {
                          for (int i = 0; i < DS.Tables[1].Rows.Count; i++)
                          {
                              if (DS.Tables[0].Rows[j]["InternalWoNo"].ToString() == DS.Tables[1].Rows[i]["InternalWoNo"].ToString() &&
                                  DS.Tables[0].Rows[j]["InternalItemCode"].ToString() == DS.Tables[1].Rows[i]["InternalItemCode"].ToString())
                              {

                                  GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                                  GrdToolPrdSumm.set_IsSubtotal(GrdToolPrdSumm.Rows - 1, false);
                                  GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 7] = DS.Tables[1].Rows[i]["ItemCode"].ToString();
                                  // GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 8] = DS.Tables[1].Rows[j]["CustPartNo"].ToString();
                                  GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 8] = DS.Tables[1].Rows[i]["ItemName"].ToString();
                                  GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 9] = DS.Tables[1].Rows[i]["QtyinNos"].ToString();
                                  GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 10] = DS.Tables[1].Rows[i]["TotalQty"].ToString();

                              }
                              if (DS.Tables[2].Rows.Count > 0)
                              {
                                  for (int k = 0; k < DS.Tables[2].Rows.Count; k++)
                                  {
                                      if (DS.Tables[1].Rows[i]["InternalWoNo"].ToString() == DS.Tables[2].Rows[k]["InternalWoNo"].ToString() &&
                                              DS.Tables[1].Rows[i]["InternalItemCode"].ToString() == DS.Tables[2].Rows[k]["InternalItemCode"].ToString()&&
                                             DS.Tables[1].Rows[i]["ItemCode"].ToString() == DS.Tables[2].Rows[k]["ItemCode"].ToString()
                                          )
                                      {

                                          GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                                          GrdToolPrdSumm.set_IsSubtotal(GrdToolPrdSumm.Rows - 1, false);
                                          GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 11] = DS.Tables[2].Rows[k]["MaterialCode"].ToString();
                                          // GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 8] = DS.Tables[1].Rows[j]["CustPartNo"].ToString();
                                          GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 12] = DS.Tables[2].Rows[k]["MaterialName"].ToString();
                                          GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 13] = DS.Tables[2].Rows[k]["Qty"].ToString();
                                          GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 14] = DS.Tables[2].Rows[k]["TotalRetQty"].ToString();

                                      }
                                  }
                              }
                          }
                      }
                  }


                   
                      //GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, true);
                    //  GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.LightBlue);
                    ////  GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdToolPrdSumm.Rows - 1, 0, GrdToolPrdSumm.Rows - 1, GrdToolPrdSumm.Cols - 1, Color.Black);
                    //      var Results3 = from row in dt1.AsEnumerable()
                    //                     where ((row.Field<string>("InternalWoNo") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1]))
                    //                     && (row.Field<string>("MouldNo") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 5]))
                    //                     && (row.Field<string>("ItemCode") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 7])))
                    //                     select row;
                    //      DataTable Found1 = new DataTable();
                    //      if (Results3.Any())
                    //      {
                    //          Found1 = Results3.CopyToDataTable();
                    //      }
                    //      if (Found1.Rows.Count > 0)
                    //      {
                    //          for (int k = 0; k < Found1.Rows.Count; k++)
                    //          {
                    //              GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                    //              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 9] = Found1.Rows[k]["OperationCode"].ToString();
                    //              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 10] = Found1.Rows[k]["OperationName"].ToString();
                    //              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 11] = Found1.Rows[k]["LocationCode"].ToString();
                    //              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 12] = Found1.Rows[k]["Inprocess"].ToString();
                    //              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 13] = Found1.Rows[k]["FirstOpeartion"].ToString();
                    //              // String SS = ((Convert.ToDouble(Found1.Rows[0]["Amount"].ToString()) / GrossInCome) * 100).ToString("F2");
                    //              // GrdPLA[GrdPLA.Rows - 1, m + 1] = SS;
                    //          }
                    //      }
                    //      //else
                    //      //{
                    //      //    GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, m] = "";
                    //      //}
                    //      //}

                          GrdToolPrdSumm.AutoSizeCols();
                      
              }
           
             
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBomReport");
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
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBomReport");
            FrmV.ShowDialog(this);
        }

        private void TxtMould_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FPRMOULD");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolBomReport");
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
            SW.SetFunctionalrights("Tool Maintenance", "Tool Bom Report");
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdToolPrdSumm.Rows = 1;
            GrdToolPrdSumm.Clear();
            TxtWoNo.Clear();
            TxtMould.Clear();
            txtMouldName.Clear();
           
        }
    }
}
