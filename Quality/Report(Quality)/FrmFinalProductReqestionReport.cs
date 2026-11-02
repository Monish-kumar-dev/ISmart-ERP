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
    public partial class FrmFinalProductReqestionReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmFinalProductReqestionReport()
        {
            InitializeComponent();
        }

        private void FrmFinalProductReqestionReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Final Product Requestion Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtRequestNo.Clear();
            TxtLocationName.Enabled = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                FrmV.Show(this);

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
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                    FrmV.Show(this);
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a ", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "RequestNo":
                    if (TxtItemCode.Text == "")
                    {
                        SW.SWComSearch("select Distinct a.RequestNo from Tbl_FRProduct a,Tbl_FRProductDt b where a.RequestNo=b.RequestNo and a.RequestDate between convert(datetime, '" + (DTP1.Text) + "',103) and convert(datetime,'" + (DTP2.Text) + "',103)", "RequestNo", "a.RequestNo", "", this, "where", "Request No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtItemCode.Text != "")
                    {
                        SW.SWComSearch("select Distinct a.RequestNo from Tbl_FRProduct a,Tbl_FRProductDt b where a.RequestNo=b.RequestNo and b.PartNo='" + (TxtItemCode.Text) + "'  and a.RequestDate between convert(datetime, '" + (DTP1.Text) + "',103) and convert(datetime,'" + (DTP2.Text) + "',103)", "RequestNo", "a.RequestNo", "", this, "where", "Request No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "ItemCode":
                    if (TxtRequestNo.Text == "")
                    {
                        SW.SWComSearch("select distinct b.PartNo,b.PartName,c.CustomerPartNo from Tbl_FRProduct a,Tbl_FRProductDt b,Tbl_ItemHd c where a.RequestNo=b.RequestNo and b.PartNo=c.ItemCode and a.RequestDate between convert(datetime, '" + (DTP1.Text) + "',103) and convert(datetime,'" + (DTP2.Text) + "',103)", "ItemCode", "b.PartNo", "b.PartName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (TxtRequestNo.Text != "")
                    {
                        SW.SWComSearch("select distinct b.PartNo,b.PartName,c.CustomerPartNo from Tbl_FRProduct a,Tbl_FRProductDt b,Tbl_ItemHd c where a.RequestNo=b.RequestNo and b.PartNo=c.ItemCode and  a.RequestNo='" + (TxtRequestNo.Text) + "' and a.RequestDate between convert(datetime, '" + (DTP1.Text) + "',103) and convert(datetime,'" + (DTP2.Text) + "',103)", "ItemCode", "b.PartNo", "b.PartName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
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

                    case "RequestNo":
                        TxtRequestNo.Text = FrmView.listvar;
                        //TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("RequestNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("RequestNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Final Product Requestion Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtRequestNo.Clear();
            TxtLocationName.Enabled = false;
            ProdWIP.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                ProdWIP.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code Should not be empty");
                    return;
                }
                LoadReport();
                ProdWIP.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void LoadReport()
        {
            DataTable dt = new DataTable();
            ProdWIP.Rows = 1;
            ProdWIP.FixedRows = 1;
            ProdWIP.Cols = 7;
            ProdWIP.WordWrap = true;

            ProdWIP.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdWIP.AllowDragging = AllowDraggingEnum.Both;
            ProdWIP.AllowFreezing = AllowFreezingEnum.Both;

            ProdWIP[0, 0] = "S.No";
            ProdWIP[0, 1] = "Request No";
            ProdWIP[0, 2] = "Part No";
            ProdWIP[0, 3] = "Part Name";
            ProdWIP[0, 4] = "Customer Part No";
            ProdWIP[0, 5] = "Stock Qty";
            ProdWIP[0, 6] = "Request Qty";


            dt = BL.FinalRequestionReport(TxtLocationCode.Text,TxtRequestNo.Text, DTP1.Text, DTP2.Text, "FinalRequest", MdlAuto.StrAccYear,TxtItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ProdWIP.Rows = ProdWIP.Rows + 1;
                    ProdWIP[ProdWIP.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 1] = dt.Rows[i]["RequestNo"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 3] = dt.Rows[i]["PartName"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 5] = dt.Rows[i]["StockQty"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 6] = dt.Rows[i]["RequestQty"].ToString();
                }
            }
            //Total
            //ProdWIP.Rows = ProdWIP.Rows + 1;
            //ProdWIP[ProdWIP.Rows - 1, 0] = "GRAND TOTAL";
            //for (int i = 3; i < ProdWIP.Cols; i++)
            //{
            //    ProdWIP[ProdWIP.Rows - 1, i] = ProdWIP.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, ProdWIP.Rows - 1, i);
            //}

            ProdWIP.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdWIP.Rows - 1, 0, ProdWIP.Rows - 1, ProdWIP.Cols - 1, Color.DarkGray);
            ProdWIP.AllowMerging = AllowMergingEnum.Free;
            ProdWIP.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdWIP.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            ProdWIP.AutoSizeCols();
            ProdWIP.AllowSorting = AllowSortingEnum.None;
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmFinalProductReqestionReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
