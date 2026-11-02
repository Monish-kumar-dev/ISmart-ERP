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
    public partial class FrmIncentiveReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();
        DataTable DTMain = new DataTable();
        DataRow DRow1;
        DataTable DTMain2 = new DataTable();
        DataRow DRow2;

        public FrmIncentiveReport()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdAnne1.Rows.Count = 1;
                if (CmbState.Text != "")
                {
                    if (CmbFromJC.Text != "")
                    {
                        if (CmbToJc.Text != "")
                        {
                             BtnProcess.Enabled = false;
                            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                            ChainStore("");
                             BtnProcess.Enabled = true;
                        }
                        else
                        {
                            MessageBox.Show("Please Select TO Jc No");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select From Jc No");
                    }
                }
                else
                {
                    MessageBox.Show("Please Select State");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChainStore(string Data)
        {
            C1.Win.C1FlexGrid.CellStyle cs;
            cs = this.GrdAnne1.Styles.Add("LargeValue");
            cs.Font = new Font(Font, FontStyle.Bold);

            C1.Win.C1FlexGrid.CellStyle cc = this.GrdAnne1.Styles.Add("ColumnColor");
            cc.BackColor = Color.Gray;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdAnne1.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightBlue;

            DataSet DS1 = new DataSet();
            DataSet DS2 = new DataSet();

            DS2 = BL.SelectDSIncentiveReport("process", CmbFromJC.Text, CmbToJc.Text, TxtAccountYear.Text, CmbState.Text);
            if (DS2.Tables[0].Rows.Count > 0 && DS2.Tables[1].Rows.Count > 0)
            {
                DataTable uniqueASO;
                DataTable uniqueASM = DS2.Tables[1].DefaultView.ToTable(true, "ASMCode");

                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Rows.Fixed = 3;
                int ColsCount = 13 * 3 + 9;
                GrdAnne1.Cols.Count = ColsCount;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;

                for (int i = 0; i < ColsCount; i++)
                    GrdAnne1[0, i] = "I N C E N T I V E   R E P O R T - " + CmbState.Text;

                int rowcount = 2;
                for (int i = 1; i <= 13; i++)
                {
                    GrdAnne1[1, rowcount + 1] = "JC" + i + "";
                    GrdAnne1[1, rowcount + 2] = "JC" + i + "";
                    GrdAnne1[1, rowcount + 3] = "JC" + i + "";
                    GrdAnne1.Cols[rowcount + 1].Visible = false;
                    GrdAnne1.Cols[rowcount + 2].Visible = false;
                    GrdAnne1.Cols[rowcount + 3].Visible = false;
                    GrdAnne1[2, rowcount + 1] = "Proj";
                    GrdAnne1[2, rowcount + 2] = "Ach";
                    GrdAnne1[2, rowcount + 3] = "% Ach";
                    rowcount += 3;
                }

                rowcount = Inc(Convert.ToInt16(CmbFromJC.Text.Substring(2)));
                for (int i = Convert.ToInt16(CmbFromJC.Text.Substring(2)); i <= Convert.ToInt16(CmbToJc.Text.Substring(2)); i++)
                {
                    GrdAnne1.Cols[rowcount + 1].Visible = true;
                    GrdAnne1.Cols[rowcount + 2].Visible = true;
                    GrdAnne1.Cols[rowcount + 3].Visible = true;
                    rowcount += 3;
                }

                GrdAnne1[1, 42] = "Total";
                GrdAnne1[1, 43] = "Total";
                GrdAnne1[1, 44] = "Total";
                GrdAnne1[2, 42] = "Proj";
                GrdAnne1[2, 43] = "Ach";
                GrdAnne1[2, 44] = "% Ach";
                GrdAnne1[2, 0] = "SI.No.";
                GrdAnne1[2, 1] = "Rep Name";
                GrdAnne1[2, 2] = "ARD Name";
                GrdAnne1.Cols[0].Visible = false;
                GrdAnne1.Cols[45].Visible = false;
                GrdAnne1.Cols[46].Visible = false;
                GrdAnne1.Cols[47].Visible = false;

                DataTable Dt = new DataTable();
                DataTable Found1 = new DataTable();

                DTMain.Rows.Clear();
                DTMain2.Rows.Clear();

                for (int i = 0; i < DS2.Tables[2].Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ASMCode"] = Convert.ToString(DS2.Tables[2].Rows[i]["ASMCode"]);
                    for (int j = 1; j <= 13; j++)
                    {
                        if (Convert.ToString(DS2.Tables[2].Rows[i]["JC" + j]) == "")
                        {
                            DRow1["JC" + j] = 0.00;
                        }
                        else
                        {
                            DRow1["JC" + j] = Convert.ToDouble(DS2.Tables[2].Rows[i]["JC" + j]);
                        }
                    }
                    DTMain.Rows.Add(DRow1);
                }

                for (int i = 0; i < DS2.Tables[3].Rows.Count; i++)
                {
                    DRow2 = DTMain2.NewRow();
                    DRow2["ASMCode"] = Convert.ToString(DS2.Tables[3].Rows[i]["ASMCode"]);
                    for (int j = 1; j <= 13; j++)
                    {
                        if (Convert.ToString(DS2.Tables[3].Rows[i]["JC" + j]) == "")
                        {
                            DRow2["JC" + j] = 0.00;
                        }
                        else
                        {
                            DRow2["JC" + j] = Convert.ToDouble(DS2.Tables[3].Rows[i]["JC" + j]);
                        }
                    }
                    DTMain2.Rows.Add(DRow2);
                }

                for (int ASMCount = 0; ASMCount < uniqueASM.Rows.Count; ASMCount++)
                {

                    var ASMResults = from row in DS2.Tables[1].AsEnumerable()
                                     where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])))
                                     select row;
                    DataTable ASODt = ASMResults.CopyToDataTable();

                    uniqueASO = ASODt.DefaultView.ToTable(true, "ASOCode");

                    for (int ASOCount = 0; ASOCount < uniqueASO.Rows.Count; ASOCount++)
                    {

                        var ASOResults = from row in ASODt.AsEnumerable()
                                         where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])) && (row.Field<string>("ASOCode") == Convert.ToString(uniqueASO.Rows[ASOCount]["ASOCode"])))
                                         select row;
                        Dt = ASOResults.CopyToDataTable();

                        for (int Counter = 0; Counter < Dt.Rows.Count; Counter++)
                        {
                            //Fill The Ard wise Projection
                            GrdAnne1.Rows.Add();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt.Rows[Counter]["ASOName"].ToString();
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Dt.Rows[Counter]["CustomerName"].ToString();
                            FillDataIndex(Dt, Counter, "Even");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 45] = Convert.ToString(Dt.Rows[Counter]["ASOCode"]);
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 46] = Convert.ToString(Dt.Rows[Counter]["ARDCode"]);
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 47] = Convert.ToString(Dt.Rows[Counter]["ASMCode"]);

                            var Results1 = from row in DS2.Tables[0].AsEnumerable()
                                           where ((row.Field<string>("Customer") == Convert.ToString(GrdAnne1[GrdAnne1.Rows.Count - 1, 46])) && (row.Field<string>("ASOCode") == Convert.ToString(GrdAnne1[GrdAnne1.Rows.Count - 1, 45])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                //Fill The Ard wise Archieve
                                FillDataIndex(Found1, 0, "Odd");
                            }
                            else
                            {
                                for (int Index = 1; Index <= 13; Index += 3)
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, Index + 3] = "0";
                                }
                            }

                            //Fill the Archieve Perecntage 
                            AssignTotalAndPercentage();
                            Found1.Rows.Clear();
                        }
                        GrdAnne1.Rows.Add();
                        this.GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cs;
                        this.GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        var newSort = from row in DS2.Tables[2].AsEnumerable()
                                      where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])) && (row.Field<string>("ASOCode") == Convert.ToString(uniqueASO.Rows[ASOCount]["ASOCode"])))
                                      select row;

                        //Fill The ASO wise Total Projection
                        DataTable NewSorting = newSort.CopyToDataTable();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Dt.Rows[0]["ASOName"].ToString() + " Total";
                        FillDataIndex(NewSorting, 0, "Even");
                        NewSorting.Rows.Clear();

                        newSort = from row in DS2.Tables[3].AsEnumerable()
                                  where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])) && (row.Field<string>("ASOCode") == Convert.ToString(uniqueASO.Rows[ASOCount]["ASOCode"])))
                                  select row;
                        //Fill The ASO wise Total Archieve
                        NewSorting = newSort.CopyToDataTable();
                        FillDataIndex(NewSorting, 0, "Odd");
                        AssignTotalAndPercentage();
                        Dt.Rows.Clear();
                    }
                    GrdAnne1.Rows.Add();
                    this.GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cs;
                    this.GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc;
                    DataTable ASMSorting = new DataTable();

                    var ASMSortTotal = from row in DTMain.AsEnumerable()
                                       where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])))
                                       group row by new { ASMCode = row.Field<string>("ASMCode") } into grp
                                       select new
                                       {
                                           ASMCodeNew = grp.Key.ASMCode,
                                           JC1 = grp.Sum(r => r.Field<double>("JC1")),
                                           JC2 = grp.Sum(r => r.Field<double>("JC2")),
                                           JC3 = grp.Sum(r => r.Field<double>("JC3")),
                                           JC4 = grp.Sum(r => r.Field<double>("JC4")),
                                           JC5 = grp.Sum(r => r.Field<double>("JC5")),
                                           JC6 = grp.Sum(r => r.Field<double>("JC6")),
                                           JC7 = grp.Sum(r => r.Field<double>("JC7")),
                                           JC8 = grp.Sum(r => r.Field<double>("JC8")),
                                           JC9 = grp.Sum(r => r.Field<double>("JC9")),
                                           JC10 = grp.Sum(r => r.Field<double>("JC10")),
                                           JC11 = grp.Sum(r => r.Field<double>("JC11")),
                                           JC12 = grp.Sum(r => r.Field<double>("JC12")),
                                           JC13 = grp.Sum(r => r.Field<double>("JC13")),
                                       };

                    ASMSorting.Columns.Add("ASMCode", typeof(string));
                    for (int j = 1; j <= 13; j++)
                    {
                        ASMSorting.Columns.Add("JC" + j, typeof(double));
                    }

                    foreach (var item in ASMSortTotal)
                    {
                        ASMSorting.Rows.Add(item.ASMCodeNew, item.JC1, item.JC2, item.JC3, item.JC4, item.JC5, item.JC6, item.JC7, item.JC8, item.JC9, item.JC10, item.JC11, item.JC12, item.JC13);
                    }
                    //Fill The ASO wise Total Projection
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])) + " Total";
                    FillDataIndex(ASMSorting, 0, "Even");
                    ASMSorting.Rows.Clear();

                    ASMSortTotal = from row in DTMain2.AsEnumerable()
                                   where ((row.Field<string>("ASMCode") == Convert.ToString(uniqueASM.Rows[ASMCount]["ASMCode"])))
                                   group row by new { ASMCode = row.Field<string>("ASMCode") } into grp
                                   select new
                                   {
                                       ASMCodeNew = grp.Key.ASMCode,
                                       JC1 = grp.Sum(r => r.Field<double>("JC1")),
                                       JC2 = grp.Sum(r => r.Field<double>("JC2")),
                                       JC3 = grp.Sum(r => r.Field<double>("JC3")),
                                       JC4 = grp.Sum(r => r.Field<double>("JC4")),
                                       JC5 = grp.Sum(r => r.Field<double>("JC5")),
                                       JC6 = grp.Sum(r => r.Field<double>("JC6")),
                                       JC7 = grp.Sum(r => r.Field<double>("JC7")),
                                       JC8 = grp.Sum(r => r.Field<double>("JC8")),
                                       JC9 = grp.Sum(r => r.Field<double>("JC9")),
                                       JC10 = grp.Sum(r => r.Field<double>("JC10")),
                                       JC11 = grp.Sum(r => r.Field<double>("JC11")),
                                       JC12 = grp.Sum(r => r.Field<double>("JC12")),
                                       JC13 = grp.Sum(r => r.Field<double>("JC13")),
                                   };

                    foreach (var item in ASMSortTotal)
                    {
                        ASMSorting.Rows.Add(item.ASMCodeNew, item.JC1, item.JC2, item.JC3, item.JC4, item.JC5, item.JC6, item.JC7, item.JC8, item.JC9, item.JC10, item.JC11, item.JC12, item.JC13);
                    }
                    //Fill The ASM wise Total Archieve
                    FillDataIndex(ASMSorting, 0, "Odd");
                    AssignTotalAndPercentage();
                    ASMSorting.Rows.Clear();

                }
                GrdAnne1.AutoSizeCol(2);

                this.GrdAnne1.Rows[0].Style = cs;
                this.GrdAnne1.Rows[1].Style = cs;
                this.GrdAnne1.Rows[2].Style = cs;
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].TextAlign = TextAlignEnum.CenterCenter;
            }
        }

        private void AssignTotalAndPercentage()
        {
            double Projection = 0.00, Archieve = 0.00, TotalProjection = 0.00, TotalArchieve = 0.00;
            for (int Percentage = 3; Percentage < 40; Percentage++)
            {
                Projection = Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Percentage]);
                Archieve = Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Percentage + 1]);
                if (GrdAnne1.Cols[Percentage].IsVisible)
                {
                    TotalProjection = TotalProjection + Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Percentage]);
                    TotalArchieve = TotalArchieve + Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Percentage + 1]);
                }
                if (Projection == 0)
                {
                    Projection = 1;
                }
                GrdAnne1[GrdAnne1.Rows.Count - 1, Percentage + 2] = ((Archieve / Projection) * 100).ToString("F0") + "%";
                GrdAnne1[GrdAnne1.Rows.Count - 1, 42] = TotalProjection;
                GrdAnne1[GrdAnne1.Rows.Count - 1, 43] = TotalArchieve;
                if (TotalProjection == 0)
                {
                    TotalProjection = 1;
                }
                GrdAnne1[GrdAnne1.Rows.Count - 1, 44] = ((TotalArchieve / TotalProjection) * 100).ToString("F0") + "%";
                Percentage += 2;
            }
        }

        private void FillDataIndex(DataTable NewSorting, int Index, string Flag)
        {
            int j = 1;
            for (int i = 1; i <= 13; i++,j+=3)
            {
                if (Flag == "Odd")
                {
                    GrdAnne1[GrdAnne1.Rows.Count - 1, j + 3] = (Convert.ToString(NewSorting.Rows[Index]["JC" + i]) == "") ? "0" : Convert.ToString(NewSorting.Rows[Index]["JC" + i]);
                }
                else
                {
                    j = j - 1;
                    GrdAnne1[GrdAnne1.Rows.Count - 1, j + 3] = (Convert.ToString(NewSorting.Rows[Index]["JC" + i]) == "") ? "0" : Convert.ToString(NewSorting.Rows[Index]["JC" + i]);
                    j = j + 1;
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbFromJC.SelectedIndex = -1;
            CmbState.SelectedIndex = -1;
            GrdAnne1.Rows.Count = 1;
            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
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

        private void FrmRedReport_Load(object sender, EventArgs e)
        {
            TxtAccountYear.Text = SW.AccountYear();
            CmbJCNO();
            DTMain.Columns.Add(new DataColumn("ASMCode", typeof(string)));
            DTMain2.Columns.Add(new DataColumn("ASMCode", typeof(string)));
            for (int i = 1; i <= 13; i++)
            {
                DTMain.Columns.Add(new DataColumn("JC" + i, typeof(double)));
                DTMain2.Columns.Add(new DataColumn("JC" + i, typeof(double)));
            }
        }

        private void CmbJCNO()
        {
            DataSet DS1 = BL.SelectDSREDReport("JCNO", "", "", TxtAccountYear.Text, CmbFromJC.Text);
            if (DS1.Tables[0].Rows.Count > 0)
            {
                CmbFromJC.Items.Clear();
                CmbToJc.Items.Clear();
                for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                {
                    CmbFromJC.Items.Add(DS1.Tables[0].Rows[i]["JCNO"].ToString());
                    CmbToJc.Items.Add(DS1.Tables[0].Rows[i]["JCNO"].ToString());
                }
            }
            if (DS1.Tables[1].Rows.Count > 0)
            {
                CmbState.Items.Clear();
                for (int i = 0; i < DS1.Tables[1].Rows.Count; i++)
                {
                    CmbState.Items.Add(DS1.Tables[1].Rows[i]["StateName"].ToString());
                }
            }

        }

        private void FrmRedReport_FormClosing(object sender, FormClosingEventArgs e)
        {

            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {

                Environment.Exit(0);
            }
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmRedReport_KeyPress(object sender, KeyPressEventArgs e)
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

        public int Inc(int i)
        {
            int k = 0;

            if (i == 1)
            {
                k = 2;
            }
            else
            {
                for (int j = 1; j <= i; j++)
                {
                    k = k + 3;
                }
            }
            return k;
        }
    }
}
