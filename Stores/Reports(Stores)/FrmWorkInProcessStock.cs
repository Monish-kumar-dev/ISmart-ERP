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
    public partial class FrmWorkInProcessStock : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmWorkInProcessStock()
        {
            InitializeComponent();
        }

        private void FrmWorkInProcessStock_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Work In Process Stock");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtLocationName.Enabled = false;
            TxtItemName.Enabled = false;

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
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
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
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
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmWorkInProcessStock");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a ", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Item":
                    //SW.SWComSearch("select distinct a.ItemCode,a.ItemName from Tbl_ItemHd a where 1=1", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct a.ItemCode,a.ItemName from Tbl_ItemHd a right join Tbl_PartStock b on a.itemcode=b.ItemCode and b.Quantity > 0", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   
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

                    case "Item":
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {
                DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {
                if (DTP2.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP1.Text), "To Date") == false)
                    {
                        DTP1.Text = "";
                        DTP1.Focus();
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {
                DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {
                if (DTP1.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), "From Date") == false)
                    {
                        DTP2.Text = "";
                        DTP2.Focus();
                    }
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Work In Process Stock");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtLocationName.Enabled = false;
            TxtItemName.Enabled = false;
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
            ProdWIP.Cols = 12;
            ProdWIP.WordWrap = true;

            ProdWIP.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdWIP.AllowDragging = AllowDraggingEnum.Both;
            ProdWIP.AllowFreezing = AllowFreezingEnum.Both;

            ProdWIP[0, 0] = "S.No";
            ProdWIP[0, 1] = "Part No";
            ProdWIP[0, 2] = "Part Name";
            ProdWIP[0, 3] = "Open Qty";
            ProdWIP[0, 4] = "Production Qty";
            ProdWIP[0, 5] = "Weight As Per Unit";
            ProdWIP[0, 6] = "Production RM Weight";
            ProdWIP[0, 7] = "Inv As Pre RG1";
            ProdWIP[0, 8] = "Sales Return";
            ProdWIP[0, 9] = "Sales Return Invoice";
            ProdWIP[0, 10] = "Scrap Qty";
            ProdWIP[0, 11] = "Close Qty";

            dt = BL.WorkInProcessStock(TxtLocationCode.Text, TxtItemCode.Text, DTP1.Text, DTP2.Text, "WIP",MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ProdWIP.Rows = ProdWIP.Rows + 1;
                    ProdWIP[ProdWIP.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 3] = dt.Rows[i]["Quantity"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 4] = dt.Rows[i]["ProdQuantity"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 5] = dt.Rows[i]["Weight"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 6] = dt.Rows[i]["ProductionRM"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 7] = dt.Rows[i]["InvoiceQty"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 8] = dt.Rows[i]["ReceivedQty"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 9] = dt.Rows[i]["SalesRetVal"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 10] = dt.Rows[i]["RejectedQty"].ToString();
                    ProdWIP[ProdWIP.Rows - 1, 11] = dt.Rows[i]["CloseQty"].ToString();
                }
            }
            //Total
            ProdWIP.Rows = ProdWIP.Rows + 1;
            ProdWIP[ProdWIP.Rows - 1, 0] = "GRAND TOTAL";
            for (int i = 3; i < ProdWIP.Cols; i++)
            {
                ProdWIP[ProdWIP.Rows - 1, i] = ProdWIP.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, ProdWIP.Rows - 1, i);
            }

            ProdWIP.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdWIP.Rows - 1, 0, ProdWIP.Rows - 1, ProdWIP.Cols - 1, Color.DarkGray);
            ProdWIP.AllowMerging = AllowMergingEnum.Free;
            ProdWIP.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdWIP.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            ProdWIP.AutoSizeCols();
            ProdWIP.AllowSorting = AllowSortingEnum.None;
        }
    }
}
