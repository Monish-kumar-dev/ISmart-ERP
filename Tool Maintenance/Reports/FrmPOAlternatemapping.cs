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
    public partial class FrmPOAlternatemapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String StrErrorResult;
   
        public FrmPOAlternatemapping()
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
                    SW.SWComSearch("PoAlternateCallsearch", "FPRWONO", "FPRWONO", TxtMould.Text, "", "", "", "", "", "", "", "");
                    break;

                case "FPRItem":

                    int selectedRow = GrdToolPrdSumm.Row;

                    SW.SWComSearch("PoAlternateCallsearch", "FPRItem", "FPRItem", Convert.ToString(GrdToolPrdSumm[selectedRow, 1]), "", "", "", "", "", "", "", "");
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


                case "FPRItem":
                   int  RowCount = GrdToolPrdSumm.Rows;
                   if ((GrdToolPrdSumm.Row + 1) == RowCount)
                    {
                        RowCount = GrdToolPrdSumm.Rows;
                        GrdToolPrdSumm[RowCount - 1, 5] = FrmViewNew.listvar;
                        GrdToolPrdSumm[RowCount - 1, 6] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(GrdToolPrdSumm);
                    }
                    else
                    {
                        int selectRow1 = GrdToolPrdSumm.Row;
                        GrdToolPrdSumm[selectRow1, 5] = FrmViewNew.listvar;
                        GrdToolPrdSumm[selectRow1, 6] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(GrdToolPrdSumm);
                    }
                    break;

                //case "FPRItem":
              




                //    TxtMould.Text = FrmViewNew.listvar;
                //    txtMouldName.Text = FrmViewNew.ListSubVar;

                //    break;
            }
        }
        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FPRWONO");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FPRWONO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
              DataTable dt = new DataTable();
              dt = BL.Poalternate("PoPend", TxtWoNo.Text, TxtMould.Text);
              DataTable dt1 = new DataTable();
            
        
              GrdToolPrdSumm.AllowMerging = AllowMergingEnum.Free;
              GrdToolPrdSumm.Rows = 1;
              GrdToolPrdSumm.FixedRows = 1;
              GrdToolPrdSumm.Cols = 7;
              GrdToolPrdSumm[0, 0] = "Sl No.";
              GrdToolPrdSumm[0, 1] = "ItemCode";
              GrdToolPrdSumm[0, 2] = "ItemName";
              GrdToolPrdSumm[0, 3] = "UOM";
              GrdToolPrdSumm[0, 4] = "Qty";
              GrdToolPrdSumm[0, 5] = "Alternate ItemCode";
              GrdToolPrdSumm[0, 6] = "Alternate ItemName";
    
            
        
              if (dt.Rows.Count > 0)
              {
                  for (int j = 0; j < dt.Rows.Count; j++)
                  {
                      GrdToolPrdSumm.Rows = GrdToolPrdSumm.Rows + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 0] = j + 1;
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 1] = dt.Rows[j]["ItemCode"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 2] = dt.Rows[j]["ItemName"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 3] = dt.Rows[j]["UOM"].ToString();
                      GrdToolPrdSumm[GrdToolPrdSumm.Rows - 1, 4] = dt.Rows[j]["Qty"].ToString();
                  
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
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

        private void BtnExport_Click_1(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdToolPrdSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void GrdToolPrdSumm_DoubleClick(object sender, EventArgs e)
        {
            if (GrdToolPrdSumm.ColSel == 5)
            {
                Callsearch("FPRItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
                FrmV.ShowDialog(this);
            }
        }

        private void GrdToolPrdSumm_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdToolPrdSumm.ColSel == 5)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FPRItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdToolPrdSumm_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdToolPrdSumm.ColSel == 5)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FPRItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoAlternateMapping");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
              
                StrAction = "Save";
            }
            else if (BtnSubmit.Text == "&Update")
            {
                StrAction = "Update";
                
            }
            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ChangeRecord(StrAction);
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
          
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
              //  CodeGen();
            }
            //if (txtCurrencyCode.Text == "")
            //{
            //    txtCurrencyCode.Text = "INR";
            //}
            //if (txtExcisetaxCode.Text == "")
            //{
            //    txtExcisetaxCode.Text = "001";
            //}
            //if (txtSaleTaxCode.Text == "")
            //{
            //    txtSaleTaxCode.Text = "001";
            //}
            DataTable DtInsert = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            //string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
            
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("InternalWono", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Itemcode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("AlternateItemcode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("AlternateItemName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < GrdToolPrdSumm.Rows; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["InternalWono"] = TxtWoNo.Text;
                DRow1["Itemcode"] = Convert.ToString(GrdToolPrdSumm[i, 1]);
                DRow1["ItemName"] = Convert.ToString(GrdToolPrdSumm[i, 2]);
                DRow1["Qty"] = Convert.ToString(GrdToolPrdSumm[i, 4]);
                DRow1["AlternateItemcode"] = Convert.ToString(GrdToolPrdSumm[i, 5]);
                DRow1["AlternateItemName"] = Convert.ToString(GrdToolPrdSumm[i, 6]);
                DRow1["SINO"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate = DtData1;
            }





            DtInsert = BL.PoAlternateMapped( TxtWoNo.Text,SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate);
            //TxtCGST.Text, TxtSGST.Text, TxtIGST.Text
            GrdToolPrdSumm.Row= 1;

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(""+ DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               // ClearData();
                SW.SetFunctionalrights("Purchase", "Purchase Order GST");
             //   SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
               // AutoComplete();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }




    }
}
