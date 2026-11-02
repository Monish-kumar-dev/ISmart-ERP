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
    public partial class FrmRedReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate = new DataTable();

        public FrmRedReport()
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
                    if (CmbJC.Text != "")
                    {
                        BtnProcess.Enabled = false;
                        this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                        ChainStore("");
                        BtnProcess.Enabled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please Select Jc No");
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
            cc1.BackColor = Color.Black;

            DataSet DS1 = new DataSet();
            DataSet DS2 = new DataSet();
            DataSet DS3 = new DataSet();
            DataSet DS4 = new DataSet();
            DS1 = BL.SelectDSREDReport("CmbProduct", CmbState.Text,CmbCategory.Text, TxtAccountYear.Text, CmbJC.Text);
            DS2 = BL.SelectDSREDReport("process", CmbState.Text, CmbCategory.Text, TxtAccountYear.Text, CmbJC.Text);
            DS3 = BL.SelectDSREDReport("process1", CmbState.Text, CmbCategory.Text, TxtAccountYear.Text, CmbJC.Text);
            GrdAnne1.Rows.Count = 3;
            GrdAnne1.Rows.Fixed = 3;

            if (DS3.Tables[0].Rows.Count > 0)
            {
                GrdAnne1.Cols.Count = 1 + DS1.Tables[0].Rows.Count * 12;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;

                for (int i = 0; i < 1 + DS1.Tables[0].Rows.Count * 12; i++)
                    GrdAnne1[0, i] = "DISTRIBUTION/ SALES / PROJECTION " + TxtAccountYear.Text;
                int k = 1;
                GrdAnne1[2, 0] = "ARD/AREA";
                for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                {
                    for (int j = 1; j < 12; j++)
                    {
                        GrdAnne1[1, k] = DS1.Tables[0].Rows[i]["SubGroupName"].ToString();
                        k++;
                    }
                    k++;
                }
                int inc = 0;
                for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                {
                    GrdAnne1.Cols[inc + 3].Visible = true;
                    GrdAnne1.Cols[inc + 4].Visible = true;
                    GrdAnne1.Cols[inc + 5].Visible = true;
                    GrdAnne1.Cols[inc + 6].Visible = true;

                    if (Cmbweek.Text != "")
                    {
                        switch (Cmbweek.Text)
                        {
                            case "1st Week":
                                GrdAnne1.Cols[inc + 4].Visible = false;
                                GrdAnne1.Cols[inc + 5].Visible = false;
                                GrdAnne1.Cols[inc + 6].Visible = false;
                                break;

                            case "2nd Week":
                                GrdAnne1.Cols[inc + 3].Visible = false;
                                GrdAnne1.Cols[inc + 5].Visible = false;
                                GrdAnne1.Cols[inc + 6].Visible = false;
                                break;

                            case "3rd Week":
                                GrdAnne1.Cols[inc + 3].Visible = false;
                                GrdAnne1.Cols[inc + 4].Visible = false;
                                GrdAnne1.Cols[inc + 6].Visible = false;
                                break;

                            case "4th Week":
                                GrdAnne1.Cols[inc + 3].Visible = false;
                                GrdAnne1.Cols[inc + 4].Visible = false;
                                GrdAnne1.Cols[inc + 5].Visible = false;
                                break;
                        }
                    }
                    GrdAnne1[2, inc + 1] = "Target - " + MdlAuto.StrAccYear;
                    GrdAnne1[2, inc + 2] = "Target - " + CmbJC.Text;
                    GrdAnne1[2, inc + 3] = "1st Week";
                    GrdAnne1[2, inc + 4] = "2nd Week";
                    GrdAnne1[2, inc + 5] = "3rd Week";
                    GrdAnne1[2, inc + 6] = "4th Week";
                    GrdAnne1[2, inc + 7] = "Achi. -" + CmbJC.Text;
                    GrdAnne1[2, inc + 8] = "% of Achi. in " + CmbJC.Text;
                    GrdAnne1[2, inc + 9] = "Sales YTD";
                    GrdAnne1[2, inc + 10] = "% of YTD Achi.";
                    GrdAnne1[2, inc + 11] = "% of Cont.";
                    this.GrdAnne1.Cols[inc+12].Style = this.GrdAnne1.Styles["ColumnColor1"];
                    inc = inc + 12;
                }
                GrdAnne1.Rows.Add();
                GrdAnne1.Rows.Add();
                this.GrdAnne1.Rows[0].Style=cs;
                this.GrdAnne1.Rows[1].Style = cs;
                this.GrdAnne1.Rows[2].Style = cs;
                this.GrdAnne1.Rows[3].Style = cs;
                this.GrdAnne1.Rows[4].Style = cs;
                this.GrdAnne1.Rows[3].Style = this.GrdAnne1.Styles["ColumnColor"];
                this.GrdAnne1.Rows[4].Style = this.GrdAnne1.Styles["ColumnColor"];

                GrdAnne1[4, 0] = "Total";
                /*fill the Total*/
                inc = 0;
                for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                {
                    DataTable DTMain = new DataTable();
                    DataTable DTMain1 = new DataTable();
                    DataRow DRow1;
                    DataRow DRow2;
                    DTMain.Columns.Add(new DataColumn("SubGroupName", typeof(string)));
                    DTMain.Columns.Add(new DataColumn("Total", typeof(double)));

                    DTMain1.Columns.Add(new DataColumn("SubGroupName", typeof(string)));
                    DTMain1.Columns.Add(new DataColumn("Week1", typeof(double)));
                    DTMain1.Columns.Add(new DataColumn("Week2", typeof(double)));
                    DTMain1.Columns.Add(new DataColumn("Week3", typeof(double)));
                    DTMain1.Columns.Add(new DataColumn("Week4", typeof(double)));

                    for (int j = 0; j < DS2.Tables[1].Rows.Count; j++)
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["SubGroupName"] = Convert.ToString(DS2.Tables[1].Rows[j]["SubGroupName"]);
                        DRow1["Total"] = Convert.ToDouble(DS2.Tables[1].Rows[j][CmbJC.Text]);
                        DTMain.Rows.Add(DRow1);
                    }

                    DataTable dt = new DataTable();
                    var newSort = from row in DTMain.AsEnumerable()
                                  where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[1, inc + 1])))
                                  group row by new { SubGroupName = row.Field<string>("SubGroupName") } into grp
                                  select new
                                  {
                                      SubGroupName = grp.Key.SubGroupName,
                                      Total = grp.Sum(r => r.Field<double>("Total"))
                                  };

                    dt.Columns.Add("SubGroupName", typeof(string));
                    dt.Columns.Add("Total", typeof(double));

                    foreach (var SubGroupName in newSort)
                    {
                        dt.Rows.Add(SubGroupName.SubGroupName, SubGroupName.Total);
                    }

                    GrdAnne1[4, inc + 1] = Convert.ToDouble(DS2.Tables[0].Rows[i]["Total"]).ToString("F0");
                    GrdAnne1[4, inc + 2] = Convert.ToDouble(dt.Rows[0]["Total"]).ToString("F0");

                    dt.Rows.Clear();
                    DTMain.Rows.Clear();
                    for (int j = 0; j < DS1.Tables[2].Rows.Count; j++)
                    {
                        DRow2 = DTMain1.NewRow();
                        DRow2["SubGroupName"] = Convert.ToString(DS1.Tables[2].Rows[j]["SubGroupName"]);
                        DRow2["Week1"] = Convert.ToDouble(DS1.Tables[2].Rows[j]["Week1"]);
                        DRow2["Week2"] = Convert.ToDouble(DS1.Tables[2].Rows[j]["Week2"]);
                        DRow2["Week3"] = Convert.ToDouble(DS1.Tables[2].Rows[j]["Week3"]);
                        DRow2["Week4"] = Convert.ToDouble(DS1.Tables[2].Rows[j]["Week4"]);
                        DTMain1.Rows.Add(DRow2);
                    }
                    DataTable dt1 = new DataTable();
                    var newSort1 = from row in DTMain1.AsEnumerable()
                                   where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[1, inc + 1])))
                                   group row by new { SubGroupName = row.Field<string>("SubGroupName") } into grp
                                   select new
                                   {
                                       SubGroupName = grp.Key.SubGroupName,
                                       Week1 = grp.Sum(r => r.Field<double>("Week1")),
                                       Week2 = grp.Sum(r => r.Field<double>("Week2")),
                                       Week3 = grp.Sum(r => r.Field<double>("Week3")),
                                       Week4 = grp.Sum(r => r.Field<double>("Week4"))
                                   };

                    dt1.Columns.Add("SubGroupName", typeof(string));
                    dt1.Columns.Add("Week1", typeof(double));
                    dt1.Columns.Add("Week2", typeof(double));
                    dt1.Columns.Add("Week3", typeof(double));
                    dt1.Columns.Add("Week4", typeof(double));

                    foreach (var SubGroupName in newSort1)
                    {
                        dt1.Rows.Add(SubGroupName.SubGroupName, SubGroupName.Week1, SubGroupName.Week2, SubGroupName.Week3, SubGroupName.Week4);
                    }
                    if (dt1.Rows.Count > 0)
                    {
                        GrdAnne1[4, inc + 3] = Convert.ToDouble(dt1.Rows[0]["Week1"]).ToString("F0");
                        GrdAnne1[4, inc + 4] = Convert.ToDouble(dt1.Rows[0]["Week2"]).ToString("F0");
                        GrdAnne1[4, inc + 5] = Convert.ToDouble(dt1.Rows[0]["Week3"]).ToString("F0");
                        GrdAnne1[4, inc + 6] = Convert.ToDouble(dt1.Rows[0]["Week4"]).ToString("F0");
                    }
                    else
                    {
                        GrdAnne1[4, inc + 3] = 0;
                        GrdAnne1[4, inc + 4] = 0;
                        GrdAnne1[4, inc + 5] = 0;
                        GrdAnne1[4, inc + 6] = 0;
                    }


                    for (int j = 0; j < DS3.Tables[0].Rows.Count; j++)
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["SubGroupName"] = Convert.ToString(DS3.Tables[0].Rows[j]["SubGroupName"]);
                        DRow1["Total"] = Convert.ToDouble(DS3.Tables[0].Rows[j]["Quantity"]);
                        DTMain.Rows.Add(DRow1);
                    }

                    newSort = from row in DTMain.AsEnumerable()
                              where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[1, inc + 1])))
                              group row by new { SubGroupName = row.Field<string>("SubGroupName") } into grp
                              select new
                              {
                                  SubGroupName = grp.Key.SubGroupName,
                                  Total = grp.Sum(r => r.Field<double>("Total"))
                              };

                    foreach (var SubGroupName in newSort)
                    {
                        dt.Rows.Add(SubGroupName.SubGroupName, SubGroupName.Total);
                    }

                    //Fill Total of ach jc
                    GrdAnne1[4, inc + 7] = Convert.ToDouble(dt.Rows[0]["Total"]).ToString("F0");

                    //fill total of ach jc ytd
                    DTMain.Rows.Clear();
                    dt.Rows.Clear();
                    for (int j = 0; j < DS3.Tables[1].Rows.Count; j++)
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["SubGroupName"] = Convert.ToString(DS3.Tables[1].Rows[j]["SubGroupName"]);
                        DRow1["Total"] = Convert.ToDouble(DS3.Tables[1].Rows[j]["Quantity"]);
                        DTMain.Rows.Add(DRow1);
                    }

                    newSort = from row in DTMain.AsEnumerable()
                              where ((row.Field<string>("SubGroupName") == Convert.ToString(GrdAnne1[1, inc + 1])))
                              group row by new { SubGroupName = row.Field<string>("SubGroupName") } into grp
                              select new
                              {
                                  SubGroupName = grp.Key.SubGroupName,
                                  Total = grp.Sum(r => r.Field<double>("Total"))
                              };

                    foreach (var SubGroupName in newSort)
                    {
                        dt.Rows.Add(SubGroupName.SubGroupName, SubGroupName.Total);
                    }

                    GrdAnne1[4, inc + 9] = Convert.ToDouble(dt.Rows[0]["Total"]).ToString("F0"); ;
                    double AchJcPer = (Convert.ToDouble(GrdAnne1[4, inc + 7]) / Convert.ToDouble(GrdAnne1[4, inc + 2])) * 100;
                    double AchJcYTDPer = (Convert.ToDouble(GrdAnne1[4, inc + 9]) / Convert.ToDouble(GrdAnne1[4, inc + 1])) * 100;
                    GrdAnne1[4, inc + 8] = Math.Ceiling(AchJcPer) + "%";
                    GrdAnne1[4, inc + 10] = Math.Ceiling(AchJcYTDPer) + "%";
                    inc = inc + 12;
                }

                //fill The Customer wise data
                inc = 0;
                for (int i = 0; i < DS1.Tables[1].Rows.Count; i++)
                {
                    int Inc1 = 0;
                    GrdAnne1.Rows.Add();
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = DS1.Tables[1].Rows[i]["CustomerName"].ToString();
                    for (int j = 0; j < DS1.Tables[0].Rows.Count; j++)
                    {
                        var Results = from row in DS2.Tables[1].AsEnumerable()
                                      where ((row.Field<string>("CustomerName") == DS1.Tables[1].Rows[i]["CustomerName"].ToString()) && (row.Field<string>("SubGroupName") == DS1.Tables[0].Rows[j]["SubGroupName"].ToString()))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 1] = Convert.ToDouble(Found.Rows[0]["Total"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 2] = Convert.ToDouble(Found.Rows[0][CmbJC.Text]).ToString("F0");
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 1] = 0;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 2] = 0;
                        }
                        Found.Rows.Clear();
                        var Results1 = from row in DS1.Tables[2].AsEnumerable()
                                       where ((row.Field<string>("CustomerName") == DS1.Tables[1].Rows[i]["CustomerName"].ToString()) && (row.Field<string>("SubGroupName") == DS1.Tables[0].Rows[j]["SubGroupName"].ToString()))
                                       select row;
                        if (Results1.Any())
                        {
                            Found = Results1.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 3] = Convert.ToDouble(Found.Rows[0]["Week1"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 4] = Convert.ToDouble(Found.Rows[0]["Week2"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 5] = Convert.ToDouble(Found.Rows[0]["Week3"]).ToString("F0");
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 6] = Convert.ToDouble(Found.Rows[0]["Week4"]).ToString("F0");
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 3] = 0;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 4] = 0;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 5] = 0;
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 6] = 0;
                        }
                        Found.Rows.Clear();
                        var Results2 = from row in DS3.Tables[0].AsEnumerable()
                                       where ((row.Field<string>("CustomerName") == DS1.Tables[1].Rows[i]["CustomerName"].ToString()) && (row.Field<string>("SubGroupName") == DS1.Tables[0].Rows[j]["SubGroupName"].ToString()))
                                       select row;
                        if (Results2.Any())
                        {
                            Found = Results2.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 7] = Convert.ToDouble(Found.Rows[0]["Quantity"]).ToString("F0");
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 7] = 0;
                        }
                        Found.Rows.Clear();
                        var Results3 = from row in DS3.Tables[1].AsEnumerable()
                                       where ((row.Field<string>("CustomerName") == DS1.Tables[1].Rows[i]["CustomerName"].ToString()) && (row.Field<string>("SubGroupName") == DS1.Tables[0].Rows[j]["SubGroupName"].ToString()))
                                       select row;
                        if (Results3.Any())
                        {
                            Found = Results3.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 9] = Convert.ToDouble(Found.Rows[0]["Quantity"]).ToString("F0");
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 9] = 0;
                        }
                        double AchJcPer = 0, AchJcYTDPer = 0;
                        AchJcPer = (Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 7]) / Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 2])) * 100;
                        AchJcYTDPer = (Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 9]) / Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 1])) * 100;
                        if (AchJcPer.ToString() != "NaN")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 8] = Math.Ceiling(AchJcPer) + "%";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 8] = "0%";
                        }
                        if (AchJcYTDPer.ToString() != "NaN")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 10] = Math.Ceiling(AchJcYTDPer) + "%";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 10] = "0%";
                        }
                        AchJcPer = (Convert.ToDouble(GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 9]) / Convert.ToDouble(GrdAnne1[4, Inc1 + 9])) * 100;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, Inc1 + 11] = Math.Round(AchJcPer) + "%";

                        Inc1 = Inc1 + 12;
                    }

                }
            }
           
            

            GrdAnne1.AutoSizeCol(0);

            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[1].AllowMerging = true;
            GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[2].TextAlign = TextAlignEnum.CenterCenter;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbJC.SelectedIndex = -1;
            CmbState.SelectedIndex = -1;
            CmbCategory.SelectedIndex = -1;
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
        }

        private void CmbJCNO()
        {
            DataSet DS1 = BL.SelectDSREDReport("JCNO", "", "", TxtAccountYear.Text, CmbJC.Text);
            if (DS1.Tables[0].Rows.Count > 0)
            {
                CmbJC.Items.Clear();
                for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                {
                    CmbJC.Items.Add(DS1.Tables[0].Rows[i]["JCNO"].ToString());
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
            if (DS1.Tables[2].Rows.Count > 0)
            {
                CmbCategory.Items.Clear();
                for (int i = 0; i < DS1.Tables[2].Rows.Count; i++)
                {
                    CmbCategory.Items.Add(DS1.Tables[2].Rows[i]["SubGroupName"].ToString());
                }
            }
        }

        private void FrmRedReport_FormClosing(object sender, FormClosingEventArgs e)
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
    }
}
