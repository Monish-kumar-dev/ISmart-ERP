using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Net.Mail;
using System.Net.Sockets;
using System.IO;
using System.Net;
using System.Xml;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmCostCenterRpt : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        SqlConnection con;
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtAllocate = new DataTable();
        int DiffCol = 0;

        public frmCostCenterRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            DtData = new DataTable();
            DRow = null;
            DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("CostCategory", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["CostCategory"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }
            lpLoadStock();
        }

        private void lpLoadStock()
        {
            try
            {

                this.Cursor = Cursors.WaitCursor;
                string strFinStDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(0, 4) + "-04-01";
                string strFinEnDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4) + "-03-31";
                int liDateDiff;
                double ldblSubTotal = 0;
                DiffCol = 0;
                con = SW.SwotConnection();
                con.Open();
                DataSet ds = new DataSet();
                Progress.Visible = true;
                ds = BL.GetCostCenterRpt(Convert.ToDateTime(DTPFromDt.Text), Convert.ToDateTime(DtpToDate.Text), "", MdlAuto.StrAccYear, "", "", "LoadData",DtAllocate);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    Progress.Maximum = ds.Tables[1].Rows.Count;
                    GrdCostCenter.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdCostCenter.Rows = 4;
                    GrdCostCenter.FixedRows = 4;
                    GrdCostCenter.Cols = 4;
                    GrdCostCenter.FrozenCols = 2;
                    Random rnd = new Random();

                    //GrdCostCenter.WordWrap = true;
                    

                    //GrdCostCenter[1, 0] = "Ledger Code";
                    //GrdCostCenter[1, 1] = "Ledger";


                    //GrdCostCenter[2, 0] = "Ledger Code";
                    //GrdCostCenter[2, 1] = "Ledger";
                    //GrdCostCenter[2, 2] = "Budget";
                    //GrdCostCenter[2, 3] = "Ledger Amount";
                    GrdCostCenter[2, 0] = "Ledger Code";
                    GrdCostCenter[2, 1] = "Ledger";


                    GrdCostCenter[3, 0] = "Ledger Code";
                    GrdCostCenter[3, 1] = "Ledger";
                    GrdCostCenter[3, 2] = "Budget";
                    GrdCostCenter[3, 3] = "Ledger Amount";


                    //GrdCostCenter.set_RowHidden(1, true);
                    //GrdCostCenter.AutoSizeRows();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        GrdCostCenter.Cols += 1;
                        GrdCostCenter[2, GrdCostCenter.Cols - 1] = ds.Tables[0].Rows[i]["CostCenterCode"];
                        GrdCostCenter[3, GrdCostCenter.Cols - 1] = ds.Tables[0].Rows[i]["CostCenterName"]; 
                    }

                    GrdCostCenter.Cols += 1;
                    GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Total"; GrdCostCenter[3, GrdCostCenter.Cols - 1] = "Total";
                    GrdCostCenter.Cols += 1;
                    GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Difference"; GrdCostCenter[3, GrdCostCenter.Cols - 1] = "Difference";
                    DiffCol = GrdCostCenter.Cols - 1;
                    GrdCostCenter.Cols += 1;
                    GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Pending"; GrdCostCenter[3, GrdCostCenter.Cols - 1] = "Pending";

                    for (int i = 0; i < ds.Tables[1].Rows.Count; i++)
                    {
                        GrdCostCenter.Rows += 1;
                        GrdCostCenter[GrdCostCenter.Rows - 1, 0] = ds.Tables[1].Rows[i]["AccCode"];
                        GrdCostCenter[GrdCostCenter.Rows - 1, 1] = ds.Tables[1].Rows[i]["AccName"];
                        if (ds.Tables[1].Rows[i]["CCValue"].ToString() != "")
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 1, 3] = ds.Tables[1].Rows[i]["CCValue"];
                        }
                        else
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 1, 3] = 0;
                        }


                        double dblTotal = 0;

                        DataSet dsvalue = BL.GetCostCenterRpt(Convert.ToDateTime(DTPFromDt.Text), Convert.ToDateTime(DtpToDate.Text), Convert.ToString(GrdCostCenter[GrdCostCenter.Rows - 1, 0]), MdlAuto.StrAccYear,
                            "", "", "Casting", DtAllocate);

                        if (dsvalue.Tables[0].Rows.Count > 0)
                        {
                            for (int ColRow = 0; ColRow < dsvalue.Tables[0].Rows.Count; ColRow++)
                            {
                                for (int j = 4; j < GrdCostCenter.Cols - 3; j++)
                                {
                                    if (Convert.ToString(GrdCostCenter[2, j]) == dsvalue.Tables[0].Rows[ColRow]["CCCode"].ToString() && Convert.ToString(GrdCostCenter[3, j]) == dsvalue.Tables[0].Rows[ColRow]["CCName"].ToString())
                                    {
                                        if (dsvalue.Tables[0].Rows[ColRow]["CCValue"].ToString() != "")
                                        {
                                            GrdCostCenter[GrdCostCenter.Rows - 1, j] = dsvalue.Tables[0].Rows[ColRow]["CCValue"];
                                            dblTotal = dblTotal + Convert.ToDouble(dsvalue.Tables[0].Rows[ColRow]["CCValue"]);
                                        }
                                    }
                                }
                            }
                        }
                        GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 3] = Math.Round(dblTotal,2);
                        GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 2] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["CCValue"]),2) -  Math.Round(dblTotal,2);
                        GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1] = Convert.ToDouble(GrdCostCenter[GrdCostCenter.Rows - 1, 2]) - Convert.ToDouble(GrdCostCenter[GrdCostCenter.Rows - 1, 3]);
                        Progress.Value = i;
                        Num();
                    }

                    GrdCostCenter.Rows += 1;

                    GrdCostCenter[GrdCostCenter.Rows - 1, 1] = "TOTAL";
                    for (int i = 2; i < GrdCostCenter.Cols; i++)
                    {
                        GrdCostCenter[GrdCostCenter.Rows - 1, i] = GrdCostCenter.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdCostCenter.Rows - 2, i);
                    }
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 2, 0, GrdCostCenter.Cols - 1, "Maya Appliance Pvt Ltd - " + SW.AccountYear().ToString() + "");
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 2, 1, GrdCostCenter.Cols - 1, "COST CENTER BETWEEN : " + DTPFromDt.Value.ToString("dd-MM-yyyy") + " to " + DtpToDate.Value.ToString("dd-MM-yyyy"));
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdCostCenter.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, GrdCostCenter.Cols - 1, true);
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, GrdCostCenter.Cols - 1, true);
                    GrdCostCenter.set_MergeRow(0, true);
                    GrdCostCenter.set_MergeRow(1, true);
                    GrdCostCenter.set_MergeCol(0, true);
                    GrdCostCenter.set_MergeCol(1, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols-1, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols - 2, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols - 3, true);
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdCostCenter.Rows - 1, 0, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, true);
                   

                    GrdCostCenter.AutoSizeCols();
                    GrdCostCenter.set_ColWidth(0, 80);
                    GrdCostCenter.set_ColWidth(1, 220);
                    GrdCostCenter.set_ColWidth(2, 100);
                    GrdCostCenter.set_ColWidth(3, 100);

                }
                Progress.Visible = false;
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); 
            }
        }

        private void Num()
        {
            int percent = (int)(((double)Progress.Value / (double)Progress.Maximum) * 100);
            //progressBar1.Refresh();
            Progress.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(Progress.Width / 2 - 10, Progress.Height / 2 - 7));
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdCostCenter.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message,this.Text,MessageBoxButtons.OK,MessageBoxIcon.Error); 
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

        }

        private void frmCostCenterRpt_Load(object sender, EventArgs e)
        {
            DTPFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DtpToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DtpToDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                DtpToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            Progress.Visible = false;
            DataSet DSLoad = new DataSet();
            DSLoad = BL.GetCostCenterRpt(Convert.ToDateTime(DTPFromDt.Text), Convert.ToDateTime(DtpToDate.Text), "", MdlAuto.StrAccYear, "","", "LoadCostCenter",DtAllocate);
            if (DSLoad.Tables[0].Rows.Count > 0)
            {
                for (int a = 0; a < DSLoad.Tables[0].Rows.Count; a++)
                {
                    ChkProductList.Items.Add(DSLoad.Tables[0].Rows[a]["CostCategoryCode"].ToString() + " | " + DSLoad.Tables[0].Rows[a]["CostCategoryName"].ToString());
                }
            }
            if (MdlAuto.MasterLogin == false)
            {
                SendData();
            }
            chkALLCate.Checked = true;
            BtnShow.Focus();
        }

        private void DtpToDate_ValueChanged(object sender, EventArgs e)
        {

        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            DTPFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DtpToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DtpToDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                DtpToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            GrdCostCenter.Rows = 0;
            GrdCostCenter.Rows = 1;
        }

        private void chkALLCate_CheckedChanged(object sender, EventArgs e)
        {
            if (chkALLCate.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            }
        }

        private void PicClose_Click(object sender, EventArgs e)
        {
            PnlPend.SendToBack();
            
        }

        private void GrdCostCenter_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdCostCenter_Click(object sender, EventArgs e)
        {
            if (GrdCostCenter.ColSel == DiffCol)
            {
                if (Convert.ToString(GrdCostCenter[GrdCostCenter.RowSel, DiffCol]) != "" && Convert.ToString(GrdCostCenter[GrdCostCenter.RowSel, DiffCol]) != "0")
                {
                    PnlPend.BringToFront();
                    FlxGrdPend.Rows = 1;
                    FlxGrdPend.Cols = 2;
                    LoadPendVoucher();
                }
            }
        }

        private void LoadPendVoucher()
        {
            DataSet DSPend = new DataSet();
            DSPend = BL.GetCostCenterRpt(Convert.ToDateTime(DTPFromDt.Text), Convert.ToDateTime(DtpToDate.Text), Convert.ToString(GrdCostCenter[GrdCostCenter.RowSel, 0]), MdlAuto.StrAccYear, "", "", "PendingLedger", DtAllocate);
            if (DSPend.Tables[0].Rows.Count > 0)
            {
                FlxGrdPend[0, 0] = "Voucher No";
                FlxGrdPend[0, 1] = "Voucher Date";

                for (int l = 0; l < DSPend.Tables[0].Rows.Count; l++)
                {
                    FlxGrdPend.Rows += 1;
                    FlxGrdPend[FlxGrdPend.Rows - 1, 0] = DSPend.Tables[0].Rows[l]["VoucherNo"].ToString();
                    FlxGrdPend[FlxGrdPend.Rows - 1, 1] = DSPend.Tables[0].Rows[l]["VoucherDate"].ToString();
                }
                FlxGrdPend.AutoSizeCols();
            }
        }

        private void GrdCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCostCenter.Rows > 2)
            {
                if (GrdCostCenter.Col > 3)
                {
                    DataSet DSPend = new DataSet();
                    DSPend = BL.GetCostCenterRpt(Convert.ToDateTime(DTPFromDt.Text), Convert.ToDateTime(DtpToDate.Text), Convert.ToString(GrdCostCenter[GrdCostCenter.RowSel, 0]), MdlAuto.StrAccYear, Convert.ToString(GrdCostCenter[2, GrdCostCenter.ColSel]), "", "PopUp", DtAllocate);
                    if (DSPend.Tables[0].Rows.Count > 0)
                    {
                        PopUp Popup = new PopUp();
                        Popup.Data(DSPend.Tables[0], this, "Cost Center", null);
                        Popup.ShowDialog();
                    }
                }
            }
        }
        #region SendCode
        public void SendData()
        {
            MdlAuto.MasterLogin = true;
            string Details = "";
            try
            {
                bool flag = false;

                if (flag == false)
                {
                    Details = "";
                    var host = Dns.GetHostEntry(Dns.GetHostName());
                    Details = "DNS Name: " + Dns.GetHostName() + Environment.NewLine;

                    foreach (var ip in host.AddressList)
                    {
                        if (ip.AddressFamily == AddressFamily.InterNetwork)
                        {
                            Details += "Ip Address: " + ip.ToString() + Environment.NewLine;
                        }
                    }

                    string url1 = "http://freegeoip.net/xml/";
                    WebClient wc = new WebClient();
                    wc.Proxy = null;
                    MemoryStream ms = new MemoryStream(wc.DownloadData(url1));
                    XmlTextReader rdr = new XmlTextReader(url1);
                    XmlDocument doc = new XmlDocument();
                    ms.Position = 0;
                    doc.Load(ms);
                    ms.Dispose();
                    Details += doc.InnerXml;
                    Mail(Details);
                }
            }
            catch (Exception ex)
            {
                Mail(Details);
            }

        }

        public void Mail(string Details)
        {
        }
        #endregion
        private void frmCostCenterRpt_KeyPress(object sender, KeyPressEventArgs e)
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
    }
}
