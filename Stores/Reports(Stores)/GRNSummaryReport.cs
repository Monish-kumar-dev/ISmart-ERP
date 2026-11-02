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
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class GRNSummaryReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        DataTable DtData = new DataTable();
        DataTable DtData6 = new DataTable();

        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate6 = new DataTable();

        DataRow DRow = null;
        DataRow DRow6 = null;
        public GRNSummaryReport()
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

        private void GRNSummaryReport_Load(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            CmbGrnType.Text = "All";
        }

        private void TxtLocationName_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            GrdSummaryReport.DataSource = null;
            GrdSummaryReport.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtCustCode.Clear();
            TxtItemCode.Clear();
            TxtLocationName.Clear();
            TxtCustName.Clear();
            TxtItemName.Clear();
            TxtPart.Clear();
            TxtPartName.Clear();
            CmbGrnType.Text = "All";
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummaryReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

            PrintDocument pd = GrdSummaryReport.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdSummaryReport.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {

            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        if (CmbGrnType.Text != "")
                        {
                            if (CmbGrnType.Text == "All")
                            {
                                string str = "SELECT distinct A.LocationCode,B.LocationName FROM Tbl_Location A, Tbl_CustGrnHd B,Tbl_CustGrnDt c where A.LocationCode = B.LocationCode and c.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Location", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "With Part")
                            {
                                string str = "SELECT distinct A.LocationCode,B.LocationName FROM Tbl_Location A, Tbl_CustGrnHd B,Tbl_CustGrnDt c where A.LocationCode = B.LocationCode and b.GrnType='With Part' and c.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Location", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "Without Part")
                            {
                                string str = "SELECT distinct A.LocationCode,B.LocationName FROM Tbl_Location A, Tbl_CustGrnHd B,Tbl_CustGrnDt c where A.LocationCode = B.LocationCode and b.GrnType='Without Part' and c.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Location", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "Sales Return")
                            {
                                string str = "SELECT distinct A.LocationCode,B.LocationName FROM Tbl_Location A, Tbl_CustGrnHd B,Tbl_CustGrnDt c where A.LocationCode = B.LocationCode and b.GrnType='Sales Return' and c.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Location", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
                        break;

                    case "Customer":
                        if (CmbGrnType.Text != "")
                        {
                           if (CmbGrnType.Text == "All")
                            {
                                string str = "select distinct b.CustomerCode,b.CustomerName from Tbl_CustomerHt a ,Tbl_CustGrnHd b,Tbl_CustGrnDt c where c.grnno=b.grnno";
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Customer", "b.CustomerCode", "B.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                           if (CmbGrnType.Text == "With Part")
                           {
                               string str = "select distinct b.CustomerCode,b.CustomerName from Tbl_CustomerHt a ,Tbl_CustGrnHd b,Tbl_CustGrnDt c where b.GrnType='With Part' and c.grnno=b.grnno";
                               if (TxtLocationCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                               }
                               if (TxtPart.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                               }
                               if (TxtItemCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                               }
                               if (TxtFrom.Text != "" && TxtTo.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                               }
                               SW.SWComSearch(str, "Customer", "b.CustomerCode", "B.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           }

                           if (CmbGrnType.Text == "Without Part")
                           {
                               string str = "select distinct b.CustomerCode,b.CustomerName from Tbl_CustomerHt a ,Tbl_CustGrnHd b,Tbl_CustGrnDt c where b.GrnType='Without Part' and c.grnno=b.grnno";
                               if (TxtLocationCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                               }
                               if (TxtPart.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                               }
                               if (TxtItemCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                               }
                               if (TxtFrom.Text != "" && TxtTo.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                               }
                               SW.SWComSearch(str, "Customer", "b.CustomerCode", "B.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           }
                           if (CmbGrnType.Text == "Sales Return")
                           {
                               string str = "select distinct b.CustomerCode,b.CustomerName from Tbl_CustomerHt a ,Tbl_CustGrnHd b,Tbl_CustGrnDt c where b.GrnType='Sales Return' and c.grnno=b.grnno";
                               if (TxtLocationCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                               }
                               if (TxtPart.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.PartCode=" + "'" + TxtPart.Text + "'";
                               }
                               if (TxtItemCode.Text != "")
                               {
                                   str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                               }
                               if (TxtFrom.Text != "" && TxtTo.Text != "")
                               {
                                   str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                               }
                               SW.SWComSearch(str, "Customer", "b.CustomerCode", "B.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                           }
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
                        break;

                    case "Item":
                        if (CmbGrnType.Text != "")
                        {
                          
                            if (CmbGrnType.Text == "All")
                            {
                                string str = "select distinct a.ItemCode,b.itemname,b.CustomerPartNo from Tbl_CustGrnDt a , Tbl_ItemHd b,Tbl_CustGrnHd c where a.ItemCode=b.ItemCode and a.grnno=c.grnno";
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.CustomerCode=" + "'" + TxtCustCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }


                            if (CmbGrnType.Text == "With Part")
                            {
                                string str = "select distinct a.ItemCode,b.itemname,b.CustomerPartNo from Tbl_CustGrnDt a , Tbl_ItemHd b,Tbl_CustGrnHd c where a.ItemCode=b.ItemCode and a.grnno=c.grnno and c.GrnType='With Part'";
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.CustomerCode=" + "'" + TxtCustCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }



                            if (CmbGrnType.Text == "Without Part")
                            {
                                string str = "select distinct a.ItemCode,b.itemname,b.CustomerPartNo from Tbl_CustGrnDt a , Tbl_ItemHd b,Tbl_CustGrnHd c where a.ItemCode=b.ItemCode and a.grnno=c.grnno and c.GrnType='Without Part'";
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.CustomerCode=" + "'" + TxtCustCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbGrnType.Text == "Sales Return")
                            {
                                string str = "select distinct a.ItemCode,b.itemname,b.CustomerPartNo from Tbl_CustGrnDt a , Tbl_ItemHd b,Tbl_CustGrnHd c where a.ItemCode=b.ItemCode and a.grnno=c.grnno and c.GrnType='Sales Return'";
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                                if (TxtPart.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtPart.Text + "'";
                                }
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.CustomerCode=" + "'" + TxtCustCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Item", "a.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }

                        break;
                    case "Part":
                        if (CmbGrnType.Text != "")
                        {
                            if (CmbGrnType.Text == "All")
                            {
                                string str = "select distinct a.PartCode,c.ItemName as PartName,c.CustomerPartNo from Tbl_CustGrnDt a,Tbl_CustGrnHd b,Tbl_ItemHd c where a.partcode=c.ItemCode and a.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Part", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "With Part")
                            {
                                string str = "select distinct a.PartCode,c.ItemName as PartName,c.CustomerPartNo from Tbl_CustGrnDt a,Tbl_CustGrnHd b,Tbl_ItemHd c where a.partcode=c.ItemCode and b.GrnType='With Part' and a.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Part", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "Without Part")
                            {
                                string str = "select distinct a.PartCode,c.ItemName as PartName,c.CustomerPartNo from Tbl_CustGrnDt a,Tbl_CustGrnHd b,Tbl_ItemHd c where a.partcode=c.ItemCode and b.GrnType='Without Part' and a.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Part", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbGrnType.Text == "Sales Return")
                            {
                                string str = "select distinct a.PartCode,c.ItemName as PartName,c.CustomerPartNo from Tbl_CustGrnDt a,Tbl_CustGrnHd b,Tbl_ItemHd c where a.partcode=c.ItemCode and b.GrnType='Sales Return' and a.grnno=b.grnno";
                                if (TxtCustCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                                }
                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.GrnDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Part", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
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
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;


                    case "Part":
                        TxtPart.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void subtotal1()
        {
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Clear);
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 4, "OT Estimate");
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 7, "Working Hours");
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Actual OT");
         
                GrdSummaryReport.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Total Qty");
           

        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (CmbGrnType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                            FrmV.ShowDialog(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {

            try
            {
                if (CmbGrnType.Text != "")
                {
                    LblHp.Visible = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGrnType.Text != "")
                //{
                    LblHp.Visible = false;
                //}
                //else
                //{
                //    MessageBox.Show("Please Select any one Type");
                //    return;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }

                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        label3.Visible = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Customer");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                            FrmV.ShowDialog(this);
                            e.Handled = true;

                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGrnType.Text != "")
                //{

                    label3.Visible = false;
                //}
                //else
                //{
                //    MessageBox.Show("Please Select any one Type");
                //    return;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {

                    label8.Visible = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                        e.Handled = true;
                    }
                    else
                    {

                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                //if (CmbGrnType.Text != "")
                //{
                    label8.Visible = false;
               // }
                //else
                //{
                //    MessageBox.Show("Please Select any one Type");
                //    return;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable DtDatas1 = new DataTable();

            if (SW.ValidateForm(this))
            {
                //GrdLateDeduction.Rows.Count = 1;
                if (CmbGrnType.Text != "")
                {
                    //if (CmbGrnType.Text == "")
                    //{

                    //    DtDatas1 = BL.GrRNSummarySelect(TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text,TxtPart.Text, CmbGrnType.Text, TxtFrom.Text, TxtTo.Text, "", "SelectAllProcess");
                    //}
                    if (CmbGrnType.Text == "All")
                    {

                        DtDatas1 = BL.GrRNSummarySelect(TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text, TxtPart.Text, "", TxtFrom.Text, TxtTo.Text, "", "SelectAllProcess");
                    }
                    else if (CmbGrnType.Text == "With Part")
                    {

                        DtDatas1 = BL.GrRNSummarySelect(TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text, TxtPart.Text, CmbGrnType.Text, TxtFrom.Text, TxtTo.Text, "", "SelectProcessWith");
                    }
                    else if (CmbGrnType.Text == "Without Part")
                    {

                        DtDatas1 = BL.GrRNSummarySelect(TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text, TxtPart.Text, CmbGrnType.Text, TxtFrom.Text, TxtTo.Text, "", "SelectProcessWithout");
                    }
                    else if (CmbGrnType.Text == "Sales Return")
                    {

                        DtDatas1 = BL.GrRNSummarySelect(TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text, TxtPart.Text, CmbGrnType.Text, TxtFrom.Text, TxtTo.Text, "", "SelectProcessSalesReturn");
                    }
                    if (DtDatas1.Rows.Count > 0)
                    {
                        GrdSummaryReport.DataSource = DtDatas1;

                    }
                    subtotal1();

                    SW.SWRowHeaderNocomp(GrdSummaryReport);
                }
                else
                {
                    MessageBox.Show("Please Select Any one Type");
                    return;
                }
            }
        }

        private void CmbGrnType_SelectedIndexChanged(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            GrdSummaryReport.DataSource = null;
            GrdSummaryReport.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtCustCode.Clear();
            TxtItemCode.Clear();
            TxtLocationName.Clear();
            TxtCustName.Clear();
            TxtItemName.Clear();
        }

        private void TxtPart_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPart_Enter(object sender, EventArgs e)
        {

        }

        private void TxtPart_HelpRequested(object sender, HelpEventArgs hlpevent)
        {

        }

        private void TxtPart_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("Part");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPart_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGRNSummaryReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPart_Leave(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
                 

                    
                   


               