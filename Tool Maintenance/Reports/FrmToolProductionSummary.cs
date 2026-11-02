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
    public partial class FrmToolProductionSummary : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String StrErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;
        public FrmToolProductionSummary()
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
                case "PrdSummWoNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "PrdSummWoNo", "PrdSummWoNo", "", "", "", "", "", "", "", "", "");
                    break;              

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "PrdSummWoNo":
                    TxtWoNo.Text = FrmViewNew.listvar;
                    TxtMould.Text = FrmViewNew.ListSubVar1;
                    txtMouldName.Text = FrmViewNew.ListSubVar2;
                   
                    break;
            }
        }
        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PrdSummWoNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolPrdSummReport");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PrdSummWoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolPrdSummReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Production Summary");
              DataTable dt = new DataTable();
              dt = BL.ToolproductionSumm("Operation", TxtWoNo.Text);
              DataTable dt1 = new DataTable();
              dt1 = BL.ToolproductionSumm("BOM", TxtWoNo.Text);
              DataTable dt2 = new DataTable();
              dt2 = BL.ToolproductionSumm("Production", TxtWoNo.Text);
              GrdToolPrdSumm.AllowMerging = AllowMergingEnum.Free;
              GrdToolPrdSumm.Rows = 3;
              GrdToolPrdSumm.FixedRows = 3;
              GrdToolPrdSumm.Cols = 5;
              GrdToolPrdSumm[0, 0] = "SL NO.";
              GrdToolPrdSumm[1, 0] = "SL NO.";
              GrdToolPrdSumm[2, 0] = "SL NO.";

              GrdToolPrdSumm[0, 1] = "Item Code";
              GrdToolPrdSumm[1, 1] = "Item Code";
              GrdToolPrdSumm[2, 1] = "Item Code";

              GrdToolPrdSumm[0, 2] = "Item Name";
              GrdToolPrdSumm[1, 2] = "Item Name";
              GrdToolPrdSumm[2, 2] = "Item Name";

              GrdToolPrdSumm[0, 3] = "Norms";
              GrdToolPrdSumm[1, 3] = "Norms";
              GrdToolPrdSumm[2, 3] = "Norms";

              GrdToolPrdSumm[0, 4] = "Jobcard Qty";
              GrdToolPrdSumm[1, 4] = "Jobcard Qty";
              GrdToolPrdSumm[2, 4] = "Jobcard Qty";

              if (dt.Rows.Count > 0)
              {
                  for (int j = 0; j < dt.Rows.Count; j++)
                  {
                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["OperationCode"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["OperationName"].ToString();
                      GrdToolPrdSumm[2, GrdToolPrdSumm.Cols - 1] = "Pending Qty";
                      GrdToolPrdSumm.Cols = GrdToolPrdSumm.Cols + 1;
                      GrdToolPrdSumm[0, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["OperationCode"].ToString();
                      GrdToolPrdSumm[1, GrdToolPrdSumm.Cols - 1] = dt.Rows[j]["OperationName"].ToString();
                      GrdToolPrdSumm[2, GrdToolPrdSumm.Cols - 1] = "Production Qty";

                  }
              }
              if (dt1.Rows.Count > 0)
              {
                  for (int j = 0; j < dt1.Rows.Count; j++)
                  {
                      GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 0] = j + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1] = dt1.Rows[j]["Itemcode"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 2] = dt1.Rows[j]["itemName"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 3] = dt1.Rows[j]["QtyinNos"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 4] = dt1.Rows[j]["TotalQty"].ToString();
                      for (int m = 5; m < GrdToolPrdSumm.Cols; m++)
                      {


                          var Results3 = from row in dt2.AsEnumerable()
                                         where ((row.Field<string>("itemcode") == Convert.ToString(GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1]))
                                         && (row.Field<string>("Operation") == Convert.ToString(GrdToolPrdSumm[0, m])) 
                                         && (row.Field<string>("PType") == Convert.ToString(GrdToolPrdSumm[2, m])))
                                         select row;
                          DataTable Found1 = new DataTable();
                          if (Results3.Any())
                          {
                              Found1 = Results3.CopyToDataTable();
                          }
                          if (Found1.Rows.Count > 0)
                          {
                              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, m] = Found1.Rows[0]["Quantity"].ToString();
                              // String SS = ((Convert.ToDouble(Found1.Rows[0]["Amount"].ToString()) / GrossInCome) * 100).ToString("F2");
                              // GrdPLA[GrdPLA.Rows - 1, m + 1] = SS;

                          }
                          else
                          {
                              GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, m] = "";
                          }
                          //}
                         
                      }

                  }
                  for (int m = 5; m < GrdToolPrdSumm.Cols; m++)
                  {
                      if (m % 2 == 0)
                      {
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, m, GrdToolPrdSumm.Rows - 1, m, Color.LightSteelBlue);
                          
                      }
                      else
                      {
                          GrdToolPrdSumm.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, m, GrdToolPrdSumm.Rows - 1, m, Color.LightYellow);
                      }
                  }
              }
              GrdToolPrdSumm.set_MergeCol(0, true);
              GrdToolPrdSumm.set_MergeCol(1, true);
              GrdToolPrdSumm.set_MergeCol(2, true);
              GrdToolPrdSumm.set_MergeCol(3, true);
              GrdToolPrdSumm.set_MergeCol(4, true);
              GrdToolPrdSumm.set_MergeRow(0, true);
              GrdToolPrdSumm.set_MergeRow(1, true);
              GrdToolPrdSumm.set_MergeRow(2, true);
             
        }

        private void TxtWoNo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PrdSummWoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolPrdSummReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void FrmToolProductionSummary_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Production Summary");
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdToolPrdSumm.Rows = 1;
        }
    }
}
