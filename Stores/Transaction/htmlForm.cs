using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Web;
using System.Net;
using System.Text.RegularExpressions;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Globalization;
using System.IO;



namespace SWOT_MFG
{
    public partial class NestingTrans : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        private DataTable dt;
        int _intIncNo;
        String TmpInc, StrAction, ErrorResult;
        SaveFileDialog sfd = new SaveFileDialog();
        string FileExtension = "";

        public NestingTrans()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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


        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            WebClient client = new WebClient();
            string html = client.DownloadString(@"file:///C:/Users/vimala/Downloads/Nesting_report%20(1).htm");
            DataSet dataSet = HtmlTableParser.ParseDataSet(html);

            GrdInv.Cols.Count = 5;
            GrdInv.Rows.Count = 1;
            int row = dataSet.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdInv[0, 0] = "Item Code";
                GrdInv[0, 1] = "Item Name";
                GrdInv[0, 2] = "Scheduled Quantity";
                GrdInv[0, 3] = "Area";
                GrdInv[0, 4] = "Amount Completed";
                // GrdInv[0, 4] = "Image";
                GrdInv[0, 5] = "Total Area";
                int j = 0;
                for (int i = 1; i <= row; i++)
                {

                    GrdInv.Rows.Add();
                    GrdInv[i, 0] = dataSet.Tables[0].Rows[j]["Column 0"].ToString();
                    GrdInv[i, 1] = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dataSet.Tables[0].Rows[j]["Column 0"].ToString());
                    GrdInv[i, 2] = dataSet.Tables[0].Rows[j]["Column 1"].ToString();
                    GrdInv[i, 3] = dataSet.Tables[0].Rows[j]["Column 2"].ToString();
                    GrdInv[i, 4] = dataSet.Tables[0].Rows[j]["Column 3"].ToString();
                    // GrdInv[i, 4] = dataSet.Tables[0].Rows[j]["Column 4"].ToString();
                    GrdInv[i, 5] = dataSet.Tables[0].Rows[j]["Column 5"].ToString();
                    j++;
                }
                GrdInv.AutoSizeCols();
            }

            GrdBlank.Cols.Count = 4;
            GrdBlank.Rows.Count = 1;
            int Blankrow = dataSet.Tables[1].Rows.Count;
            if (Blankrow > 0)
            {
                GrdBlank.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdBlank[0, 0] = "Item Code";
                GrdBlank[0, 1] = "Item Name";
                GrdBlank[0, 2] = "Area";
                GrdBlank[0, 3] = "Nested Quantity";
                // GrdBlank[0, 3] = "Image";
                GrdBlank[0, 4] = "Utilization rate";
                //GrdInv[0, 5] = "Total Area";
                int k = 0;
                for (int l = 1; l <= Blankrow; l++)
                {

                    GrdBlank.Rows.Add();
                    GrdBlank[l, 0] = dataSet.Tables[1].Rows[k]["Column 0"].ToString();
                    GrdBlank[l, 1] = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dataSet.Tables[1].Rows[k]["Column 0"].ToString());
                    GrdBlank[l, 2] = dataSet.Tables[1].Rows[k]["Column 1"].ToString();
                    GrdBlank[l, 3] = dataSet.Tables[1].Rows[k]["Column 2"].ToString();
                    //GrdBlank[l, 3] = dataSet.Tables[1].Rows[k]["Column 3"].ToString();
                    GrdBlank[l, 4] = dataSet.Tables[1].Rows[k]["Column 4"].ToString();
                    // GrdBlank[i, 5] = dataSet.Tables[0].Rows[j]["Column 5"].ToString();
                    k++;
                }
                GrdBlank.AutoSizeCols();
            }


        }

        public class HtmlTableParser
        {
            private const RegexOptions ExpressionOptions = RegexOptions.Singleline | RegexOptions.Multiline | RegexOptions.IgnoreCase;

            private const string CommentPattern = "<!--(.*?)-->";
            private const string TablePattern = "<table[^>]*>(.*?)</table>";
            private const string HeaderPattern = "<th[^>]*>(.*?)</th>";
            private const string RowPattern = "<tr[^>]*>(.*?)</tr>";
            private const string CellPattern = "<td[^>]*>(.*?)</td>";

            /// <summary>
            /// Given an HTML string containing n table tables, parse them into a DataSet containing n DataTables.
            /// </summary>
            /// <param name="html">An HTML string containing n HTML tables</param>
            /// <returns>A DataSet containing a DataTable for each HTML table in the input HTML</returns>
            public static DataSet ParseDataSet(string html)
            {
                DataSet dataSet = new DataSet();
                MatchCollection tableMatches = Regex.Matches(
                    WithoutComments(html),
                    TablePattern,
                    ExpressionOptions);

                foreach (Match tableMatch in tableMatches)
                {
                    dataSet.Tables.Add(ParseTable(tableMatch.Value));
                }

                return dataSet;
            }

            /// <summary>
            /// Given an HTML string containing a single table, parse that table to form a DataTable.
            /// </summary>
            /// <param name="tableHtml">An HTML string containing a single HTML table</param>
            /// <returns>A DataTable which matches the input HTML table</returns>
            public static DataTable ParseTable(string tableHtml)
            {
                string tableHtmlWithoutComments = WithoutComments(tableHtml);

                DataTable dataTable = new DataTable();

                MatchCollection rowMatches = Regex.Matches(
                    tableHtmlWithoutComments,
                    RowPattern,
                    ExpressionOptions);

                dataTable.Columns.AddRange(tableHtmlWithoutComments.Contains("<th")
                                               ? ParseColumns(tableHtml)
                                               : GenerateColumns(rowMatches));

                ParseRows(rowMatches, dataTable);

                return dataTable;
            }

            /// <summary>
            /// Strip comments from an HTML stirng
            /// </summary>
            /// <param name="html">An HTML string potentially containing comments</param>
            /// <returns>The input HTML string with comments removed</returns>
            private static string WithoutComments(string html)
            {
                return Regex.Replace(html, CommentPattern, string.Empty, ExpressionOptions);
            }

            /// <summary>
            /// Add a row to the input DataTable for each row match in the input MatchCollection
            /// </summary>
            /// <param name="rowMatches">A collection of all the rows to add to the DataTable</param>
            /// <param name="dataTable">The DataTable to which we add rows</param>
            private static void ParseRows(MatchCollection rowMatches, DataTable dataTable)
            {
                for (var i = 1; i < rowMatches.Count; i++)
                //foreach (Match rowMatch in rowMatches)
                {
                    // if the row contains header tags don't use it - it is a header not a row
                    //if (!rowMatch.Value.Contains("<th"))
                    //{
                    DataRow dataRow = dataTable.NewRow();

                    MatchCollection cellMatches = Regex.Matches(
                        rowMatches[i].Value,
                        CellPattern,
                        ExpressionOptions);

                    for (int columnIndex = 0; columnIndex < cellMatches.Count; columnIndex++)
                    {
                        dataRow[columnIndex] = cellMatches[columnIndex].Groups[1].ToString();
                    }

                    dataTable.Rows.Add(dataRow);
                    // }
                }
            }

            /// <summary>
            /// Given a string containing an HTML table, parse the header cells to create a set of DataColumns
            /// which define the columns in a DataTable.
            /// </summary>
            /// <param name="tableHtml">An HTML string containing a single HTML table</param>
            /// <returns>A set of DataColumns based on the HTML table header cells</returns>
            private static DataColumn[] ParseColumns(string tableHtml)
            {
                MatchCollection headerMatches = Regex.Matches(
                    tableHtml,
                    HeaderPattern,
                    ExpressionOptions);

                return (from Match headerMatch in headerMatches
                        select new DataColumn(headerMatch.Groups[1].ToString())).ToArray();
            }

            /// <summary>
            /// For tables which do not specify header cells we must generate DataColumns based on the number
            /// of cells in a row (we assume all rows have the same number of cells).
            /// </summary>
            /// <param name="rowMatches">A collection of all the rows in the HTML table we wish to generate columns for</param>
            /// <returns>A set of DataColumns based on the number of celss in the first row of the input HTML table</returns>
            private static DataColumn[] GenerateColumns(MatchCollection rowMatches)
            {
                int columnCount = Regex.Matches(
                    rowMatches[0].ToString(),
                    CellPattern,
                    ExpressionOptions).Count;

                //var data = columnCount;

                //var sss = data.Select(tr => tr
                //    .Elements("td")
                //    .Select(td => td.InnerText.Trim())
                //    .ToArray());
                return (from index in Enumerable.Range(0, columnCount)
                        // select new DataColumn(Convert.ToString(data))).ToArray();
                        select new DataColumn("Column " + Convert.ToString(index))).ToArray();
            }
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Please Select the Location Code !", SW.strCompanyName);
                TxtLocationCode.Focus();
                return;
            }
            if (TxtFilePath.Text == "")
            {
                MessageBox.Show("Kindly please attach the document !", SW.strCompanyName);
                return;
            }

            WebClient client = new WebClient();
            string htm = "file:///" + "" + TxtFilePath.Text + "";
            /*string html = client.DownloadString(@"file:///C:/Users/vimala/Downloads/Nesting_report%20(1).htm"); TxtFilePath*/
            string html = client.DownloadString(@" " + htm + "");
            DataSet dataSet = HtmlTableParser.ParseDataSet(html);

            GrdInv.Cols.Count = 7;
            GrdInv.Rows.Count = 1;
            int row = dataSet.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
               /* GrdInv[0, 0] = "Name";
                GrdInv[0, 1] = "Scheduled Quantity";
                GrdInv[0, 2] = "Area";
                GrdInv[0, 3] = "Amount Completed";
                // GrdInv[0, 4] = "Image";
                GrdInv[0, 4] = "Total Area";*/

                //str1 = dt.Rows[0]["CertNo1"].ToString();
                //if ((str1.Contains("192.168.2.101")))
                //{
                //    str1 = str1.Replace("192.168.2.101", "192.168.1.93");
                //}
                //else
                //{
                //    str1 = str1.Replace("192.168.2.93", "192.168.2.101");
                //}
                int j = 0;
                for (int i = 1; i <= row; i++)
                {
                    String a = "";
                    GrdInv.Rows.Add();
                    GrdInv[i, 1] = dataSet.Tables[0].Rows[j]["Column 0"].ToString();
                    GrdInv[i, 2] = SW.SWGet_Name("ITEMNAME", "TBL_ITEMHD", "ITEMCODE", dataSet.Tables[0].Rows[j]["Column 0"].ToString());
                    GrdInv[i, 3] = dataSet.Tables[0].Rows[j]["Column 1"].ToString();
                    String Len = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).ToString();
                    int Length = Len.Length;
                    if (Length > 9)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 6);
                    }
                    else if (Length == 5)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 5);
                    }
                    else if (Length == 4)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 4);
                    }
                    else if (Length == 3)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 3);
                    }
                    else if (Length == 2)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 2);
                    }
                    else if (Length == 1)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 1);
                    }
                    else if (Length == 9)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 5);
                    }
                    else if (Length == 7)
                    {
                        a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 7);
                    }
                    //else if (Length == 11)
                    //{
                    //    a = Convert.ToString(dataSet.Tables[0].Rows[j]["Column 2"]).Substring(0, 11);
                    //}
                   // GrdInv[i, 3] = dataSet.Tables[0].Rows[j]["Column 2"].ToString();
                    GrdInv[i, 4] = a.ToString();
                    GrdInv[i, 5] = dataSet.Tables[0].Rows[j]["Column 3"].ToString();
                   // Double SchQty = Convert.ToDouble(dataSet.Tables[0].Rows[j]["Column 2"]);
                    if (Convert.ToString(a) != "")
                    {
                        Double SchQty = Convert.ToDouble(a);
                        Double Area = Convert.ToDouble(dataSet.Tables[0].Rows[j]["Column 3"]);
                        GrdInv[i, 6] = Math.Round(SchQty * Area);
                    }
                  
                    j++;
                }
                GrdInv.AutoSizeCols();
                SW.SWRowHeaderNocomp(GrdInv);
            }

            GrdBlank.Cols.Count = 6;
            GrdBlank.Rows.Count = 1;
            int Blankrow = dataSet.Tables[1].Rows.Count;
            if (Blankrow > 0)
            {
                GrdBlank.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                /*GrdBlank[0, 0] = "Name";
                GrdBlank[0, 1] = "Area";
                GrdBlank[0, 2] = "Nested Quantity";
                // GrdBlank[0, 3] = "Image";
                GrdBlank[0, 3] = "Utilization rate";
                //GrdInv[0, 5] = "Total Area";*/
                int k = 0;
                for (int l = 1; l <= Blankrow; l++)
                {
                    String Separation = "";
                    GrdBlank.Rows.Add();
                    GrdBlank[l, 1] = dataSet.Tables[1].Rows[k]["Column 0"].ToString();
                    string sp = (Convert.ToString(GrdBlank[l, 1]));
                    string[] sps;
                    sps = sp.Split("_".ToCharArray());
                    Separation = sps[0];

                    GrdBlank[l, 1] = Separation.ToString();

                    String Length = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", Separation);
                    String Width = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", Separation);

                    //String Length = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", dataSet.Tables[1].Rows[k]["Column 0"].ToString());
                    //String Width = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", dataSet.Tables[1].Rows[k]["Column 0"].ToString());
                    if (Separation.ToString() != "")
                    {
                        GrdBlank[l, 2] = SW.SWGet_Name("ITEMNAME", "TBL_ITEMHD", "ITEMCODE", Separation.ToString());
                    }
                    else
                    {
                        GrdBlank[l, 2] = SW.SWGet_Name("ITEMNAME", "TBL_ITEMHD", "ITEMCODE", dataSet.Tables[1].Rows[k]["Column 0"].ToString());
                    }
                    GrdBlank[l, 3] = Convert.ToDouble(Length) * Convert.ToDouble(Width);
                    GrdBlank[l, 4] = dataSet.Tables[1].Rows[k]["Column 2"].ToString();
                    //GrdBlank[l, 3] = dataSet.Tables[1].Rows[k]["Column 3"].ToString();
                    GrdBlank[l, 5] = dataSet.Tables[1].Rows[k]["Column 4"].ToString();
                    // GrdBlank[i, 5] = dataSet.Tables[0].Rows[j]["Column 5"].ToString();
                    k++;
                }
                GrdBlank.AutoSizeCols();
                SW.SWRowHeaderNocomp(GrdBlank);
            }
        }

        private void htmlForm_Load(object sender, EventArgs e)
        {

        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                _intIncNo = SW.SWGetMaxCode("Tbl_NestingHd", "Inc_No", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = "NS" + "-" + TxtLocationCode.Text + "-" + Convert.ToString(String.Format("{0:D4}", _intIncNo)) + "/" + MdlAuto.StrAccYear;
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select LocationCode,LocationName from Tbl_Location where 1=1", "Location", "LocationCode", "LocationName", this, "Where", "Location Code", "Location Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        SW.SWComSearch("Select distinct a.EntryNo,a.EntryDt,Name as ItemCode,ItemName from Tbl_NestingHd a,Tbl_NestingDtInform b,tbl_itemhd c where a.EntryNo=b.EntryNo and b.Name=c.ItemCode ", "EntryNo", "a.EntryNo", "a.EntryDt", this, "Where", "Entry No", "Entry Date", "desc", "ItemCode", "Item Code", "ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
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
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "EntryNo":
                        TxtEntrySno.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (Convert.ToString(TxtLocationCode.Text) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        TxtFilePath.Text = file;
                        FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                    }
                }
            }
            else
            {
                MessageBox.Show("Please Select the Location Code !", SW.strCompanyName);
                TxtLocationCode.Focus();
                return;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Please Select the Location Code !", SW.strCompanyName);
                    TxtLocationCode.Focus();
                    return;
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GrdInv))
                    {
                        if (SW.SWFlxGridValidate(GrdBlank))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Name", typeof(string)));
            DtData.Columns.Add(new DataColumn("Scheduledquantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("Area", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amountcompleted", typeof(string)));
            DtData.Columns.Add(new DataColumn("Totalarea", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(string)));


            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Name", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Area", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Nestingquantity", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Utilizationrate", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(string)));



            for (int i = 1; i < GrdInv.Rows.Count; i++)
            {
                if (Convert.ToString(GrdInv[i, 1]) != "")
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = TxtEntryNo.Text;
                    DRow["Name"] = Convert.ToString(GrdInv[i, 1]);
                    DRow["Scheduledquantity"] = Convert.ToString(GrdInv[i, 3]);
                    DRow["Area"] = Convert.ToString(GrdInv[i, 4]);
                    DRow["Amountcompleted"] = Convert.ToString(GrdInv[i, 5]);
                    DRow["Totalarea"] = Convert.ToString(GrdInv[i, 6]);
                    DRow["SINO"] = Convert.ToInt32(i);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }


            for (int i = 1; i < GrdBlank.Rows.Count; i++)
            {
                if (Convert.ToString(GrdBlank[i, 1]) != "")
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = TxtEntryNo.Text;
                    DRow1["Name"] = Convert.ToString(GrdBlank[i, 1]);
                    DRow1["Area"] = Convert.ToString(GrdBlank[i, 3]);
                    DRow1["Nestingquantity"] = Convert.ToString(GrdBlank[i, 4]);
                    DRow1["Utilizationrate"] = Convert.ToString(GrdBlank[i, 5]);
                    DRow1["SINO"] = Convert.ToInt32(i);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }


            DtInsert = BL.NestingTrans(TxtEntryNo.Text, TxtEntryDt.Text, _intIncNo, TxtLocationCode.Text, MdlAuto.StrAccYear, MdlAuto.StrUserName, TxtFilePath.Text,
              DtAllocate, DtAllocate1, FlagType);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Entry No" + " " + TxtEntryNo.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdInv.Rows.Count = 1;
                GrdInv.Rows.Count = 2;
                GrdBlank.Rows.Count = 1;
                GrdBlank.Rows.Count = 2;
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void GrdSupplierPO_MouseClick(object sender, MouseEventArgs e)
        {

            int CurrentRow = GrdNestEdit.Row;

            if (GrdNestEdit.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdNestEdit[CurrentRow, 1]) != "")
                    {
                        if (GrdNestEdit.ColSel == 5)
                        {
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtEntryNo.Text = Convert.ToString(GrdNestEdit[CurrentRow, 1]);
                            TxtEntryDt.Text = Convert.ToDateTime(GrdNestEdit[CurrentRow, 2]).ToString("dd/MM/yyyy");
                            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_NestingHd", "EntryNo", TxtEntryNo.Text);
                            TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            DisplayDtTable(Convert.ToString(GrdNestEdit[CurrentRow, 1]));
                            DisplayDtTable1(Convert.ToString(GrdNestEdit[CurrentRow, 1]));
                            TabCntrl.SelectedTab = TabPg1;
                            TxtLocationCode.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            GrdNestEdit.Col = 1;
                        }
                        else if (GrdNestEdit.ColSel == 6)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }


                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectNestingTrans("Delete", Convert.ToString(GrdNestEdit[CurrentRow, 1]));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                GrdNestEdit.Col = 1;

                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtEntrySno.Clear();
                                    FillGrid("FillGrid", "");
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            GrdNestEdit.Col = 1;

                        }
                    }
                }
            }
        }

        private void FillGrid(string Type, String EntryNo)
        {
            DataTable dt = new DataTable();
            if (Type == "ShowAll")
            {
                dt = BL.SelectNestingTrans("ShowAll", EntryNo);
            }
            else if (Type == "Get")
            {
                dt = BL.SelectNestingTrans("Get", EntryNo);
            }
            else
            {
                dt = BL.SelectNestingTrans("FillGrid", EntryNo);
            }
            if (dt.Rows.Count > 0)
            {
                GrdNestEdit.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdNestEdit);
            }
            if (dt.Rows.Count == 0)
            {
                GrdNestEdit.DataSource = dt;
                GrdNestEdit.Refresh();
            }

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtEntrySno.Text != "")
            {
                FillGrid("Get", TxtEntrySno.Text);
            }
            else
            {
                MessageBox.Show("Please Select the EntryNo !", SW.strCompanyName);
                TxtEntrySno.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtEntrySno.Clear();
            FillGrid("ShowAll", "");
        }


        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = GrdNestEdit.Row;
            GrdInv.Rows.Count = 1;
            DataTable dt = BL.SelectNestingTrans("SelectDt", PoNo);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdInv.Rows.Add();
                    GrdInv[i + 1, 1] = dt.Rows[i]["Name"].ToString();
                    GrdInv[i + 1, 2] = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dt.Rows[i]["Name"].ToString());
                    GrdInv[i + 1, 3] = dt.Rows[i]["ScheduledQty"].ToString();
                    GrdInv[i + 1, 4] = dt.Rows[i]["Area"].ToString();
                    GrdInv[i + 1, 5] = dt.Rows[i]["AmountCompleted"].ToString();
                    GrdInv[i + 1, 6] = dt.Rows[i]["Totalarea"].ToString();
                }
                SW.SWRowHeaderNoComp(GrdInv);
            }
        }

        public void DisplayDtTable1(string PoNo)
        {
            int CurrentRow = GrdNestEdit.Row;
            GrdBlank.Rows.Count = 1;
            DataTable dt = BL.SelectNestingTrans("SelectDt1", PoNo);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdBlank.Rows.Add();
                    GrdBlank[i + 1, 1] = dt.Rows[i]["Name"].ToString();
                    GrdBlank[i + 1, 2] = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dt.Rows[i]["Name"].ToString());
                    GrdBlank[i + 1, 3] = dt.Rows[i]["Area"].ToString();
                    GrdBlank[i + 1, 4] = dt.Rows[i]["NestingQty"].ToString();
                    GrdBlank[i + 1, 5] = dt.Rows[i]["Utilizationrate"].ToString();
                }
                SW.SWRowHeaderNoComp(GrdBlank);
            }

        }

        private void TabCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TabCntrl.SelectedTab.Text == "Edit")
            {
                FillGrid("FillGrid", "");

            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtEntrySno.Clear();
                }
            }
        }

        private void TxtEntrySno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntrySno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntrySno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NestingCal");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                GrdInv.Rows.Count = 1;
                GrdInv.Rows.Count = 2;
                GrdBlank.Rows.Count = 1;
                GrdBlank.Rows.Count = 2;
            }
        }

        private void NestingTrans_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

    }
}
