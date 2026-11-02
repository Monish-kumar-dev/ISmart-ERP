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
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmProductionCardReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        public FrmProductionCardReport()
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

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 2; y++)
                {
                    GV[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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

       

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdAnne1.Rows.Count = 1;
                if (CmbJC.Text != "")
                {
                    this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    ChainStore("");
                }
                else
                {
                    MessageBox.Show("Please Select Jc No");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChainStore(string State)
        {
            DataTable Dt1 = new DataTable();
            DataSet DS2 = new DataSet();
            DataSet DS3 = new DataSet();
            DataSet DS4 = new DataSet();
            Dt1 = BL.SelectProductionCardReport("JcDate", CmbCategory.Text, "", TxtAccountYear.Text, CmbJC.Text);
            DS2 = BL.SelectDSProductionCardReport("Process", CmbCategory.Text, "", TxtAccountYear.Text, CmbJC.Text);
            DS3 = BL.SelectDSProductionCardReport("ProcessDate", CmbCategory.Text, "", TxtAccountYear.Text, CmbJC.Text);
            DS4 = BL.SelectDSProductionCardReport("ProcessLeave", CmbCategory.Text, "", TxtAccountYear.Text, CmbJC.Text);

            GrdAnne1.Rows.Count = 2;
            GrdAnne1.Rows.Fixed = 2;

            GrdAnne1.Cols.Count = Dt1.Rows.Count+16;
            // allow merging (that's the whole point)

            //set merging, dragging and freezing permissions
            GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
            GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < Dt1.Rows.Count + 16;i++)
                GrdAnne1[0, i] = "DAILY PRODUCTION REPORT "+TxtAccountYear.Text+" - "+ CmbJC.Text;
            
            GrdAnne1[1, 0] = "SL NO";
            GrdAnne1[1, 1] = "PRODUCT";
            GrdAnne1[1, 2] = "Code";
            GrdAnne1[1, 3] = "MODEL";
            GrdAnne1[1, 4] = "JC Cum Schedule qty";
            GrdAnne1[1, 5] = "Curent JC Schedule qty";
            GrdAnne1[1, 6] = "FG Job Card Total qty";
            GrdAnne1[1, 7] = "FG MRS Total qty ";


            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Cols[1].AllowMerging = true;
            GrdAnne1.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            for (int i = 0; i < Dt1.Rows.Count; i++)
            {
                GrdAnne1[1, i+8] = Dt1.Rows[i]["FinalDate"].ToString();
            }
            GrdAnne1[1, Dt1.Rows.Count + 8 + 0] = "Total";
            GrdAnne1[1, Dt1.Rows.Count + 8 + 1] = "Achieved %";
            int Jc=Convert.ToInt16( CmbJC.Text.Substring(2))-1;
            GrdAnne1[1, Dt1.Rows.Count + 8 + 2] = "Up to JC "+Jc;
            GrdAnne1[1, Dt1.Rows.Count + 8 + 3] = "Cum Prod";
            GrdAnne1[1, Dt1.Rows.Count + 8 + 4] = "Pending JC Cum Schedule";
            GrdAnne1[1, Dt1.Rows.Count + 8 + 5] = "Pending Curent JC Schedule";
            GrdAnne1[1, Dt1.Rows.Count + 8 + 6] = "Pending FG Job Card Total qty";
            GrdAnne1[1, Dt1.Rows.Count + 8 + 7] = "Pending FG MRS Total qty";
            this.GrdAnne1.Styles["Fixed"].WordWrap = true;
            this.GrdAnne1.Rows[0].Height = 30;
            this.GrdAnne1.Rows[1].Height = 2*this.GrdAnne1.Rows.DefaultSize;
            GrdAnne1.Cols[2].Visible = false;
            GrdAnne1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Cols[0].TextAlign = TextAlignEnum.CenterCenter;
            if (DS2.Tables[0].Rows.Count > 0)
            {
                for (int z = 0; z < DS2.Tables[1].Rows.Count; z++)
                {
                    double Total = 0, CumProd = 0, PendJCCum = 0, PendCurJc = 0, PendMRSQty=0;
                    for (int i = 0; i < DS2.Tables[0].Rows.Count; i++)
                    {
                        if (DS2.Tables[0].Rows[i]["SubGroupName"].ToString() == DS2.Tables[1].Rows[z]["SubGroupName"].ToString())
                        {
                            GrdAnne1.Rows.Add();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = DS2.Tables[0].Rows[i]["SubGroupName"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = DS2.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = DS2.Tables[0].Rows[i]["ItemName"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = DS2.Tables[0].Rows[i]["JCCumQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = DS2.Tables[0].Rows[i]["CurrentJCQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = DS2.Tables[0].Rows[i]["JobcardQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = DS2.Tables[0].Rows[i]["MRSQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8 + 7] = Convert.ToDouble(DS2.Tables[0].Rows[i]["JobcardQty"])- Convert.ToDouble(DS2.Tables[0].Rows[i]["MRSQty"]);
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8 + 2] = Convert.ToDouble(DS2.Tables[0].Rows[i]["UPJCQty"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8 + 6] = Convert.ToDouble(DS2.Tables[0].Rows[i]["CurrentJCQty"]) - Convert.ToDouble(DS2.Tables[0].Rows[i]["JobcardQty"]);
                            var Results = from row in DS3.Tables[0].AsEnumerable()
                                          where ((row.Field<string>("ItemCode") == DS2.Tables[0].Rows[i]["ItemCode"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }
                            if (Found.Rows.Count > 0)
                            {
                                for (int j = 0; j < Dt1.Rows.Count; j++)
                                {
                                    var Results1 = from row in Found.AsEnumerable()
                                                   where ((row.Field<string>("ProductionDate") == Convert.ToString(GrdAnne1[1, j + 8])))
                                                   select row;
                                    DataTable Found1 = new DataTable();
                                    if (Results1.Any())
                                    {
                                        Found1 = Results1.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        GrdAnne1[GrdAnne1.Rows.Count - 1, j + 8] = Convert.ToInt32(Found1.Rows[0]["Qty"]);
                                    }
                                    else
                                    {
                                        GrdAnne1[GrdAnne1.Rows.Count - 1, j + 8] = "0";
                                    }
                                }
                            }
                            else
                            {
                                for (int j = 0; j < Dt1.Rows.Count; j++)
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, j + 8] = "0";
                                }
                            }

                        }
                    }


                    for (int k = 2; k < GrdAnne1.Rows.Count; k++)
                    {
                        if (Convert.ToString(GrdAnne1[k,1]) == DS2.Tables[1].Rows[z]["SubGroupName"].ToString())
                        {
                            double Data = 0;
                            double Acheceived = 0.00;
                            for (int j = 8; j < Dt1.Rows.Count + 8; j++)
                            {
                                double NewRow = 0.00;
                                if (Convert.ToString(GrdAnne1[k, j]) != "")
                                {
                                    NewRow = Convert.ToDouble(GrdAnne1[k, j]);
                                }
                                Data = Data + NewRow;
                            }
                            Total = Total + Data;
                            GrdAnne1[k, Dt1.Rows.Count + 8] = Data;
                            GrdAnne1[k, Dt1.Rows.Count + 11] = Data + Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 10]);
                            CumProd = CumProd + Data + Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 10]);
                            GrdAnne1[k, Dt1.Rows.Count + 12] = Convert.ToDouble(GrdAnne1[k, 5]) - Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 6]); //Convert.ToDouble(GrdAnne1[i, 4]) - Convert.ToDouble(GrdAnne1[i, Dt1.Rows.Count + 11]);
                            PendJCCum = PendJCCum + Convert.ToDouble(GrdAnne1[k, 5]) - Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 6]);
                            GrdAnne1[k, Dt1.Rows.Count + 13] = Convert.ToDouble(GrdAnne1[k, 5]) - Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 12]);
                            PendCurJc = PendCurJc + Convert.ToDouble(GrdAnne1[k, 5]) - Convert.ToDouble(GrdAnne1[k, Dt1.Rows.Count + 12]);
                            PendMRSQty = PendMRSQty + (Convert.ToDouble(GrdAnne1[k, 6]) - Convert.ToDouble(GrdAnne1[k, 7]));
                            Acheceived = (Data / Convert.ToDouble(GrdAnne1[k, 5])) * 100;
                            if (Acheceived > 100)
                            {
                                GrdAnne1[k, Dt1.Rows.Count + 9] = 100.00;
                            }
                            else
                            {
                                GrdAnne1[k, Dt1.Rows.Count + 9] = Acheceived.ToString("F2");
                            }
                        }
                    }

                    for (int e = 0; e < DS2.Tables[2].Rows.Count; e++)
                    {
                        if (DS2.Tables[2].Rows[e]["SubGroupName"].ToString() == DS2.Tables[1].Rows[z]["SubGroupName"].ToString())
                        {
                            GrdAnne1.Rows.Add();
                            this.GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].StyleNew.BackColor = Color.Gray;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = DS2.Tables[2].Rows[e]["JCCumQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = DS2.Tables[2].Rows[e]["CurrentJCQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = DS2.Tables[2].Rows[e]["JobcardQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = DS2.Tables[2].Rows[e]["MRSQty"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8 + 2] = Convert.ToDouble(DS2.Tables[2].Rows[e]["UPJCQty"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8 + 6] = Convert.ToDouble(DS2.Tables[2].Rows[e]["CurrentJCQty"]) - Convert.ToDouble(DS2.Tables[2].Rows[e]["JobcardQty"]);
                            for (int j = 0; j < Dt1.Rows.Count; j++)
                            {
                                var Results1 = from row in DS3.Tables[1].AsEnumerable()
                                               where ((row.Field<string>("ProductionDate") == Convert.ToString(GrdAnne1[1, j + 8])) && (row.Field<string>("SubGroupName") == Convert.ToString(DS2.Tables[2].Rows[e]["SubGroupName"])))
                                               select row;
                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, j + 8] = Convert.ToInt32(Found1.Rows[0]["Qty"]);
                                }
                                else
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, j + 8] = "0";
                                }
                            }
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 8] = Total;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 11] = CumProd;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 12] = PendJCCum;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 13] = PendCurJc;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 15] = PendMRSQty;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Dt1.Rows.Count + 9] = 0;
                        }

                    }
                }
                GrdAnne1.AutoSizeCol(3);
                GrdAnne1.AutoSizeCols();
                RowHeaderNoComp(GrdAnne1);
            }
         
            for (int j = 0; j < Dt1.Rows.Count; j++)
            {
                var Results1 = from row in DS4.Tables[0].AsEnumerable()
                               where ((row.Field<string>("LeaveDate") == Convert.ToString(GrdAnne1[1, j + 8])))
                               select row;
                DataTable Found1 = new DataTable();
                if (Results1.Any())
                {
                    Found1 = Results1.CopyToDataTable();
                }
                if (Found1.Rows.Count > 0)
                {
                    C1.Win.C1FlexGrid.CellStyle cc = this.GrdAnne1.Styles.Add("ColumnColor");
                    cc.BackColor = Color.Pink;
                    this.GrdAnne1.Cols[j + 8].Style = this.GrdAnne1.Styles["ColumnColor"];
                    // GrdAnne1.Cols[j + 8].Style.BackColor = Color.Red;
                }
               
            }
            C1.Win.C1FlexGrid.CellStyle cs;
            cs = this.GrdAnne1.Styles.Add("LargeValue");
            cs.Font = new Font(Font, FontStyle.Bold);
            this.GrdAnne1.Rows[0].Style = cs;
            this.GrdAnne1.Rows[1].Style = cs;
            GrdAnne1.Rows.Add(2);
            for (int z = 0; z < DS2.Tables[1].Rows.Count; z++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + z + 1] = DS2.Tables[1].Rows[z]["SubGroupName"].ToString();
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + z + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Target";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS2.Tables[2].Rows.Count; e++)
            {

                var asd = from row in DS2.Tables[2].AsEnumerable()
                          where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[GrdAnne1.Rows.Count - 2, 3 + e + 1])))
                          select row;
                DataTable Row = asd.CopyToDataTable();
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Convert.ToDouble(Row.Rows[0]["JCCumQty"]).ToString("F0");
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Achieved";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 , cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {

                var asd = from row in DS3.Tables[2].AsEnumerable()
                          where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[GrdAnne1.Rows.Count - 3, 3 + e + 1])))
                          select row;
                DataTable Row = asd.CopyToDataTable();
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] =Convert.ToDouble( Row.Rows[0]["Qty"]).ToString("F0");
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Target / Day";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Convert.ToDouble(Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 3, 3 + e + 1]) / (Dt1.Rows.Count - DS4.Tables[0].Rows.Count)).ToString("F0");
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Working Days";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Dt1.Rows.Count - DS4.Tables[0].Rows.Count;
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Days Worked";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                var asd = from row in DS3.Tables[1].AsEnumerable()
                          where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[GrdAnne1.Rows.Count - 6, 3 + e + 1])))
                          select row;
                DataTable Row = asd.CopyToDataTable();
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Row.Rows.Count;
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Average/day";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Convert.ToDouble(Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 5, 3 + e + 1]) / Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 2, 3 + e + 1])).ToString("F0");
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "Balance";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] =Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 7, 3 + e + 1]) - Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 6, 3 + e + 1]);
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            GrdAnne1.Rows.Add();
            GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = "To be Achieved/Day";
            this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3, cs);
            for (int e = 0; e < DS3.Tables[2].Rows.Count; e++)
            {
                GrdAnne1[GrdAnne1.Rows.Count - 1, 3 + e + 1] = Convert.ToDouble(Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 2, 3 + e + 1]) /(Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 5, 3 + e + 1]) - Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 4, 3 + e + 1]))).ToString("F0");
                this.GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 3 + e + 1, cs);
            }
            
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbJC.SelectedIndex = -1;
            CmbCategory.SelectedIndex = -1;
            GrdAnne1.Rows.Count = 1;
            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdAnne1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdAnne1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }


        private void FrmAnnexureI_Load(object sender, EventArgs e)
        {
            try
            {
                TxtAccountYear.Text = SW.AccountYear();
                CmbJCNO();

                //GrdTrial.Rows.Count = 2;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbJCNO()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionCardReport("JCNO", "", "", TxtAccountYear.Text, CmbJC.Text);
            if (dt45.Rows.Count > 0)
            {
                CmbJC.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbJC.Items.Add(dt45.Rows[i]["JCNO"].ToString());
                }
            }
            dt45.Rows.Clear();
            dt45 = BL.SelectProductionCardReport("CmbProduct", "", "", TxtAccountYear.Text, CmbJC.Text);
            if (dt45.Rows.Count > 0)
            {
                CmbCategory.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    CmbCategory.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }

        private void CmbState_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

    }
}
