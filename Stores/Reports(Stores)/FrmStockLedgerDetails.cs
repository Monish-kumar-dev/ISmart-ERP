using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmStockLedgerDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmStockLedgerDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNoComp(GrdStockLedger);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
              ///  FillItems();
                TxtSub.Focus();
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    
                    case "ItemCode":
                       
                         if (TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT a.ItemCode,a.ItemName,b.CustomerPartNo from viwItemStkRpt a,Tbl_ItemHd b where a.ItemCode = B.ItemCode and SubGroupCode='" + TxtSupCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                         else if (cmbCategory.Text == "Raw Material")
                            {
                                SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Raw Material' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                         else if (cmbCategory.Text == "Component")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Component' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Consumable")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Consumable' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Asset")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Asset' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Scarp")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Scarp' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "BOC")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='BOC' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }

                         else if (cmbCategory.Text == "Direct Consumables")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Direct Consumables' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Electricals")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Electricals' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Handling Eqiupment")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Handling Eqiupment' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Machine Tools")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Machine Tools' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Packing")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Packing' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Plant Maintenance")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Plant Maintenance' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Printing Stationary")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Printing Stationary' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Safety Consumables")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Safety Consumables' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Stranger")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Stranger' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Variable Consumables")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Variable Consumables' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Welding Consumables")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Welding Consumables' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else if (cmbCategory.Text == "Cut Bit")
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and b.Category='Cut Bit' ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                         else  
                         {
                             SW.SWComSearch("Select DISTINCT A.ItemCode,B.ItemName,b.CustomerPartNo from Tbl_ItemStockTrans A,Tbl_ItemHd B where A.ItemCode = B.ItemCode ", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                         }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SubGroup":

                        if (TxtItemCode.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT SubGroupCode,SubGroupName from viwItemStkRpt where Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "SubGroupCode", "SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select DISTINCT SubGroupCode,SubGroupName from viwItemStkRpt", "SubGroup", "SubGroupCode", "SubGroupName", this, "", "SubGroup Code", "SubGroup Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                       
                        break;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "SubGroup":
                        TxtSupCode.Text = FrmView.listvar;
                        TxtSub.Text = FrmView.ListSubVar;                        
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    cmd.Dispose();
                    con.Close();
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdStockLedger.Rows.Count = 1;
            dt.Rows.Clear();
            dt = BL.SelectStockLedger(TxtItemCode.Text, TxtSub.Text, TxtFrom.Text, TxtTo.Text, "ItemStockLedger", MdlAuto.StrAccYear, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdStockLedger.Rows.Add();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["TransFlag"].ToString();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["TransType"].ToString();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["SubGroupName"].ToString();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = dt.Rows[i]["ItemCode"].ToString();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = dt.Rows[i]["ItemName"].ToString();
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["Quantity"];
                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["UOM"].ToString();
                }

            }
            SW.SWRowHeaderNoComp(GrdStockLedger);
        }

        //private void FillItems()
        //{
        //    GrdStockLedger.Rows.Count = 1;
        //    dt.Rows.Clear();
        //    if (CmbRptType.Text == "Ledger Details")
        //    {

        //        //if (TxtItemCode.Text == "")
        //        //{
        //        //    MessageBox.Show("Item Name Should Be Must", SW.strCompanyName);
        //        //    return;
        //        //}

                
        //        //if (TxtLocationCode.Text != "" && TxtItemCode.Text != "")
        //        if (TxtLocationCode.Text != "" )
        //        {
        //            GrdStockLedger.Cols.Count = 16;
        //            dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "BetweenDates", MdlAuto.StrAccYear, "", "");
        //            //GrdStockLedger.DataSource = dt;
        //            GrdStockLedger[0, 1] = "Trans. Type";
        //            GrdStockLedger[0, 2] = "Voucher";
        //            GrdStockLedger[0, 3] = "Trans. No";
        //            GrdStockLedger[0, 4] = "Trans. Date";
        //            GrdStockLedger[0, 5] = "GRN No";
        //            GrdStockLedger[0, 6] = "Item Code";
        //            GrdStockLedger[0, 7] = "Customer PartNo";
        //            GrdStockLedger[0, 8] = "Item Name";

        //            GrdStockLedger[0, 9] = "Vendor Code";
        //            GrdStockLedger[0, 10] = "Vendor Name";

        //            GrdStockLedger[0, 11] = "Opening Qty";
        //            GrdStockLedger[0, 12] = "Inward Qty";
        //            GrdStockLedger[0, 13] = "Outward Qty";
        //            GrdStockLedger[0, 14] = "Closing Qty";

        //            GrdStockLedger.Cols[11].Visible = false;
        //            GrdStockLedger.Cols[1].Visible = true;
        //            GrdStockLedger.Cols[2].Visible = true;
        //            GrdStockLedger.Cols[3].Visible = true;
        //            GrdStockLedger.Cols[4].Visible = true;
        //            GrdStockLedger.Cols[5].Visible = true;
        //            GrdStockLedger.Cols[12].Visible = true;
        //            GrdStockLedger.Cols[14].Visible = true;
        //            GrdStockLedger.Cols[15].Visible = false;

        //            CellStyle cs = GrdStockLedger.Styles.Add("First");
        //            cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
        //            GrdStockLedger.Rows[0].Style = cs;
        //            GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //            if (dt.Rows.Count > 0)
        //            {
        //                LblNoRecordFound.Visible = false;
        //                for (int i = 0; i < dt.Rows.Count; i++)
        //                {
        //                    GrdStockLedger.Rows.Add();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["Transtype"].ToString();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["VoucherType"].ToString();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["TransNo"].ToString();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = dt.Rows[i]["GrnNo"].ToString();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());

        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToString(dt.Rows[i]["VendorCode"]);
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToString(dt.Rows[i]["VendorName"]);

        //                    if (Convert.ToDouble(dt.Rows[i]["OPENQTY"]) > 0)
        //                    {
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
        //                        GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightSeaGreen;
        //                    }
        //                    else
        //                    {
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
        //                    }
        //                    if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] == "")
        //                    {
        //                        if (Convert.ToDouble(dt.Rows[i]["INQTY"]) > 0)
        //                        {

        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["INQTY"].ToString());
        //                            if (GrdStockLedger.Rows.Count > 2)
        //                            {
        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
        //                            }
        //                            else
        //                            {
        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
        //                            }
        //                            GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightGreen;
        //                        }
        //                        else
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
        //                        }
        //                    }
        //                    if (Convert.ToDouble(dt.Rows[i]["OUTQTY"]) > 0)
        //                    {
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = string.Format("{0:F4}", dt.Rows[i]["OUTQTY"].ToString());
        //                        if (GrdStockLedger.Rows.Count > 2)
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
        //                        }
        //                        else
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
        //                        }
        //                        GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightCyan;
        //                    }
        //                    else
        //                    {
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
        //                    }

        //                }
        //                SW.SWRowHeaderNoComp(GrdStockLedger);
        //                GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Opening Qty");
        //                GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "In Qty");
        //                GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Out Qty");
        //                //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 12);
        //                //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 13);


        //                //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";
        //                double STkQty = (Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString())) - Convert.ToDouble((GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]).ToString());
        //                //GrdStockLedger.Rows.Add();
        //                //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "CLOSING QUANTITY";
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = STkQty;
        //                //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 14);
        //                GrdStockLedger.AutoSizeCols();
        //            }
        //        }
        //        else if (TxtLocationCode.Text != "" && cmbCategory.Text != "")
        //        {
        //            GrdStockLedger.Cols.Count = 16;
        //            dt = BL.SelectStockLedger(TxtLocationCode.Text, "", TxtFrom.Text, TxtTo.Text, "BetweenDates", MdlAuto.StrAccYear, "", cmbCategory.Text);
        //            //GrdStockLedger.DataSource = dt;
        //            GrdStockLedger[0, 1] = "Trans. Type";
        //            GrdStockLedger[0, 2] = "Voucher";
        //            GrdStockLedger[0, 3] = "Trans. No";
        //            GrdStockLedger[0, 4] = "Trans. Date";
        //            GrdStockLedger[0, 5] = "GRN No";
        //            GrdStockLedger[0, 6] = "Item Code";
        //            GrdStockLedger[0, 7] = "Customer PartNo";
        //            GrdStockLedger[0, 8] = "Item Name";

        //            GrdStockLedger[0, 9] = "Vendor Code";
        //            GrdStockLedger[0, 10] = "Vendor Name";

        //            GrdStockLedger[0, 11] = "Opening Qty";
        //            GrdStockLedger[0, 12] = "Inward Qty";
        //            GrdStockLedger[0, 13] = "Outward Qty";
        //            GrdStockLedger[0, 14] = "Closing Qty";

        //            GrdStockLedger.Cols[11].Visible = false;
        //            GrdStockLedger.Cols[1].Visible = true;
        //            GrdStockLedger.Cols[2].Visible = true;
        //            GrdStockLedger.Cols[3].Visible = true;
        //            GrdStockLedger.Cols[4].Visible = true;
        //            GrdStockLedger.Cols[5].Visible = true;
        //            GrdStockLedger.Cols[12].Visible = true;
        //            GrdStockLedger.Cols[14].Visible = true;
        //            GrdStockLedger.Cols[15].Visible = false;

        //            CellStyle cs = GrdStockLedger.Styles.Add("First");
        //            cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
        //            GrdStockLedger.Rows[0].Style = cs;

        //            //double itemIn;
        //            //double itemOut;
        //            //double itemClose;
        //            //itemIn = 0;
        //            //itemOut = 0;
        //            //itemClose = 0;
        //            //string issueitemCode = string.Empty;
        //            //string oldissueitemCode = string.Empty;
        //            //string CloseItemCode = string.Empty;
        //            int OPENQTY = 0;
        //            double INQTY = 0;
        //            double OUTQTY = 0;
        //            string PrevItemCode = "";
        //            string CurrentItemCode = "";
        //            GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //            if (dt.Rows.Count > 0)
        //            {
        //                LblNoRecordFound.Visible = false;
        //                for (int i = 0; i < dt.Rows.Count; i++)
        //                {
        //                    CurrentItemCode = dt.Rows[i]["ItemCode"].ToString();
        //                    if (i == 0)
        //                    {
        //                        //CurrentItemCode = dt.Rows[i]["ItemCode"].ToString();
        //                        PrevItemCode = dt.Rows[i]["ItemCode"].ToString();
        //                    }


        //                    if (PrevItemCode != CurrentItemCode)
        //                    {
        //                        GrdStockLedger.Rows.Add();
        //                        SW.SWRowHeaderNoComp(GrdStockLedger);
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = INQTY;
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = OUTQTY;
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = (INQTY - OUTQTY);
        //                        GrdStockLedger.AutoSizeCols();
        //                        GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.DarkGray;
        //                        PrevItemCode = CurrentItemCode;
        //                        INQTY = 0;
        //                        OUTQTY = 0;
        //                        i = i - 1;
        //                    }
        //                    else
        //                    {
        //                        GrdStockLedger.Rows.Add();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["Transtype"].ToString();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["VoucherType"].ToString();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["TransNo"].ToString();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = dt.Rows[i]["GrnNo"].ToString();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToString(dt.Rows[i]["VendorCode"]);
        //                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToString(dt.Rows[i]["VendorName"]);

        //                        if (Convert.ToDouble(dt.Rows[i]["OPENQTY"]) > 0)
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
        //                            GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightSeaGreen;
        //                            INQTY = INQTY + Convert.ToDouble(dt.Rows[i]["OPENQTY"].ToString());
        //                        }
        //                        else
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
        //                        }
        //                        if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] == "")
        //                        {
        //                            if (Convert.ToDouble(dt.Rows[i]["INQTY"]) > 0)
        //                            {

        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["INQTY"].ToString());
        //                                if (GrdStockLedger.Rows.Count > 2)
        //                                {
        //                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
        //                                    INQTY = INQTY + Convert.ToDouble(dt.Rows[i]["INQTY"].ToString());
        //                                }
        //                                else
        //                                {
        //                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
        //                                }
        //                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightGreen;
        //                            }
        //                            else
        //                            {
        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
        //                            }
        //                        }
        //                        if (Convert.ToDouble(dt.Rows[i]["OUTQTY"]) > 0)
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = string.Format("{0:F4}", dt.Rows[i]["OUTQTY"].ToString());
        //                            if (GrdStockLedger.Rows.Count > 2)
        //                            {
        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
        //                                OUTQTY = OUTQTY + Convert.ToDouble(dt.Rows[i]["OUTQTY"].ToString());
        //                            }
        //                            else
        //                            {
        //                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
        //                            }
        //                            GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightCyan;
        //                        }
        //                        else
        //                        {
        //                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
        //                        }
        //                    }

        //                    //SW.SWRowHeaderNoComp(GrdStockLedger);
        //                    //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Opening Qty");
        //                    //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "In Qty");
        //                    //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Out Qty");
        //                    ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = itemIn.ToString();
        //                    ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = itemOut.ToString();
        //                    ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";
        //                    //double STkQty = (Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString())) - Convert.ToDouble((GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]).ToString());
        //                    ////GrdStockLedger.Rows.Add();
        //                    ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "CLOSING QUANTITY";
        //                    //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = STkQty;
        //                    ////GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 14);
        //                    // GrdStockLedger.AutoSizeCols();
        //                }

        //                GrdStockLedger.Rows.Add();
        //                SW.SWRowHeaderNoComp(GrdStockLedger);
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = INQTY;
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = OUTQTY;
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = (INQTY - OUTQTY);
        //                GrdStockLedger.AutoSizeCols();
        //                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.DarkGray;
        //            }
        //        }
        //    }
        //    else if(CmbRptType.Text == "Cummulative")
        //    {
        //        GrdStockLedger.Cols.Count = 15;
        //        DataTable OpenQty = new DataTable();
        //        DataTable InQty = new DataTable();
        //        DataTable OutQty = new DataTable();
        //        DataTable Rate = new DataTable();


        //        dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", MdlAuto.StrAccYear, "", "");
        //        Rate = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate", MdlAuto.StrAccYear, "", "");
        //        GrdStockLedger[0, 1] = "Trans. Type";
        //        GrdStockLedger.Cols[1].Visible = false;
        //        GrdStockLedger.Cols[2].Visible = false;
        //        GrdStockLedger.Cols[3].Visible = false;
        //        GrdStockLedger.Cols[4].Visible = false;
        //        GrdStockLedger.Cols[5].Visible = false;
        //        GrdStockLedger.Cols[9].Visible = true;
        //        GrdStockLedger.Cols[12].Visible = true;
        //        GrdStockLedger.Cols[13].Visible = true;
        //        GrdStockLedger.Cols[14].Visible = true;
        //        GrdStockLedger[0, 6] = "Item Code";
        //        GrdStockLedger[0, 7] = "Customer PartNo";
        //        GrdStockLedger[0, 8] = "Item Name";
        //        GrdStockLedger[0, 9] = "Opening Qty";
        //        GrdStockLedger[0, 10] = "Inward Qty";
        //        GrdStockLedger[0, 11] = "Outward Qty";
        //        GrdStockLedger[0, 12] = "Closing Qty";
        //        GrdStockLedger[0, 13] = "Rate";
        //        GrdStockLedger[0, 14] = "Amount";
        //      //  GrdStockLedger[0, 12] = "Stock Value";

        //        CellStyle cs = GrdStockLedger.Styles.Add("First");
        //        cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
        //        GrdStockLedger.Rows[0].Style = cs;
        //        GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        //        if (dt.Rows.Count > 0)
        //        {

        //            LblNoRecordFound.Visible = false;
        //            string UOM = "";
        //            double Weight = 0.00;
        //            for (int i = 0; i < dt.Rows.Count; i++)
        //            {
        //                GrdStockLedger.Rows.Add();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["CustomerPartNo"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = dt.Rows[i]["OPENQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = dt.Rows[i]["INQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = dt.Rows[i]["OUTQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = dt.Rows[i]["CLOSEQTY"].ToString();
        //                var Results = from row in Rate.AsEnumerable()
        //                              where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
        //                              select row;
        //                DataTable Found = new DataTable();
        //                if (Results.Any())
        //                {
        //                    Found = Results.CopyToDataTable();
        //                }

        //                if (Found.Rows.Count > 0)
        //                {
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = Found.Rows[0]["Rate"];
        //                    UOM = Convert.ToString(Found.Rows[0]["PurchaseUom"]);
        //                    if (Convert.ToString(Found.Rows[0]["WeightQty"]) != "")
        //                    {
        //                        Weight = Convert.ToDouble(Found.Rows[0]["WeightQty"]);
        //                    }
        //                    else
        //                    {
        //                        Weight = 0.00;
        //                    }

        //                }
        //                else
        //                {
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "0.00";
        //                    UOM = "";
        //                    Weight = 0.00;
        //                }

        //                //if (UOM.ToUpper().Trim() == "KGS" || UOM.ToUpper().Trim() == "KG")
        //                //{
        //                //    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Weight * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
        //                //}
        //                //else
        //                //{
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
        //               // }
        //            }
        //            SW.SWRowHeaderNoComp(GrdStockLedger);
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 9, "Opening Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 10, "In Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Out Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Closing Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Rate");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Amount");
        //           // GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Stock Value");
        //            GrdStockLedger.AutoSizeCols();
        //        }
        //    }
        //    else if (CmbRptType.Text == "All")
        //    {
        //        GrdStockLedger.Cols.Count = 15;
        //        DataTable OpenQty = new DataTable();
        //        DataTable InQty = new DataTable();
        //        DataTable OutQty = new DataTable();
        //        DataTable Rate = new DataTable();


        //        dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", MdlAuto.StrAccYear,"All",cmbCategory.Text);
        //        Rate = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate", MdlAuto.StrAccYear, "All", cmbCategory.Text);
        //        GrdStockLedger[0, 1] = "Trans. Type";
        //        GrdStockLedger.Cols[1].Visible = false;
        //        GrdStockLedger.Cols[2].Visible = false;
        //        GrdStockLedger.Cols[3].Visible = false;
        //        GrdStockLedger.Cols[4].Visible = false;
        //        GrdStockLedger.Cols[5].Visible = false;
        //        GrdStockLedger.Cols[9].Visible = true;
        //        GrdStockLedger.Cols[12].Visible = true;
        //        GrdStockLedger.Cols[13].Visible = true;
        //        GrdStockLedger.Cols[14].Visible = true;
        //        GrdStockLedger[0, 6] = "Item Code";
        //        GrdStockLedger[0, 7] = "Customer PartNo";
        //        GrdStockLedger[0, 8] = "Item Name";
        //        GrdStockLedger[0, 9] = "Opening Qty";
        //        GrdStockLedger[0, 10] = "Inward Qty";
        //        GrdStockLedger[0, 11] = "Outward Qty";
        //        GrdStockLedger[0, 12] = "Closing Qty";
        //        GrdStockLedger[0, 13] = "Rate";
        //        GrdStockLedger[0, 14] = "Amount";
        //        //  GrdStockLedger[0, 12] = "Stock Value";

        //        CellStyle cs = GrdStockLedger.Styles.Add("First");
        //        cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
        //        GrdStockLedger.Rows[0].Style = cs;
        //        GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        //        if (dt.Rows.Count > 0)
        //        {

        //            LblNoRecordFound.Visible = false;
        //            string UOM = "";
        //            double Weight = 0.00;
        //            for (int i = 0; i < dt.Rows.Count; i++)
        //            {
        //                GrdStockLedger.Rows.Add();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["CustomerPartNo"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = dt.Rows[i]["OPENQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = dt.Rows[i]["INQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = dt.Rows[i]["OUTQTY"].ToString();
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = dt.Rows[i]["CLOSEQTY"].ToString();
        //                var Results = from row in Rate.AsEnumerable()
        //                              where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
        //                              select row;
        //                DataTable Found = new DataTable();
        //                if (Results.Any())
        //                {
        //                    Found = Results.CopyToDataTable();
        //                }

        //                if (Found.Rows.Count > 0)
        //                {
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = Found.Rows[0]["Rate"];
        //                    UOM = Convert.ToString(Found.Rows[0]["PurchaseUom"]);
        //                    if (Convert.ToString(Found.Rows[0]["WeightQty"]) != "")
        //                    {
        //                        Weight = Convert.ToDouble(Found.Rows[0]["WeightQty"]);
        //                    }
        //                    else
        //                    {
        //                        Weight = 0.00;
        //                    }

        //                }
        //                else
        //                {
        //                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "0.00";
        //                    UOM = "";
        //                    Weight = 0.00;
        //                }

        //                //if (UOM.ToUpper().Trim() == "KGS" || UOM.ToUpper().Trim() == "KG")
        //                //{
        //                //    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Weight * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
        //                //}
        //                //else
        //                //{
        //                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
        //                // }
        //            }
        //            SW.SWRowHeaderNoComp(GrdStockLedger);
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 9, "Opening Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 10, "In Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Out Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Closing Qty");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Rate");
        //            GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Amount");
        //            // GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Stock Value");
        //            GrdStockLedger.AutoSizeCols();
        //        }
        //    }
        //    else
        //    {
        //        LblNoRecordFound.Visible = true;
        //    }
        //}




        private void FillItems()
        {
            GrdStockLedger.Rows.Count = 1;
            dt.Rows.Clear();
            if (CmbRptType.Text == "Ledger Details")
            {

                //if (TxtItemCode.Text == "")
                //{
                //    MessageBox.Show("Item Name Should Be Must", SW.strCompanyName);
                //    return;
                //}


                if (TxtLocationCode.Text != "" && TxtItemCode.Text != "")
                {
                    GrdStockLedger.Cols.Count = 16;
                    dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "BetweenDates", MdlAuto.StrAccYear, "", "");
                    //GrdStockLedger.DataSource = dt;
                    GrdStockLedger[0, 1] = "Trans. Type";
                    GrdStockLedger[0, 2] = "Voucher";
                    GrdStockLedger[0, 3] = "Trans. No";
                    GrdStockLedger[0, 4] = "Trans. Date";
                    GrdStockLedger[0, 5] = "GRN No";
                    GrdStockLedger[0, 6] = "Item Code";
                    GrdStockLedger[0, 7] = "Customer PartNo";
                    GrdStockLedger[0, 8] = "Item Name";

                    GrdStockLedger[0, 9] = "Vendor Code";
                    GrdStockLedger[0, 10] = "Vendor Name";

                    GrdStockLedger[0, 11] = "Opening Qty";
                    GrdStockLedger[0, 12] = "Inward Qty";
                    GrdStockLedger[0, 13] = "Outward Qty";
                    GrdStockLedger[0, 14] = "Closing Qty";

                    GrdStockLedger.Cols[11].Visible = false;
                    GrdStockLedger.Cols[1].Visible = true;
                    GrdStockLedger.Cols[2].Visible = true;
                    GrdStockLedger.Cols[3].Visible = true;
                    GrdStockLedger.Cols[4].Visible = true;
                    GrdStockLedger.Cols[5].Visible = true;
                    GrdStockLedger.Cols[12].Visible = true;
                    GrdStockLedger.Cols[14].Visible = true;
                    GrdStockLedger.Cols[15].Visible = false;

                    CellStyle cs = GrdStockLedger.Styles.Add("First");
                    cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
                    GrdStockLedger.Rows[0].Style = cs;
                    GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    if (dt.Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdStockLedger.Rows.Add();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["Transtype"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["VoucherType"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["TransNo"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = dt.Rows[i]["GrnNo"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());

                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToString(dt.Rows[i]["VendorCode"]);
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToString(dt.Rows[i]["VendorName"]);

                            if (Convert.ToDouble(dt.Rows[i]["OPENQTY"]) > 0)
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightSeaGreen;
                            }
                            else
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                            }
                            if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] == "")
                            {
                                if (Convert.ToDouble(dt.Rows[i]["INQTY"]) > 0)
                                {

                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["INQTY"].ToString());
                                    if (GrdStockLedger.Rows.Count > 2)
                                    {
                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
                                    }
                                    else
                                    {
                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
                                    }
                                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightGreen;
                                }
                                else
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                                }
                            }
                            if (Convert.ToDouble(dt.Rows[i]["OUTQTY"]) > 0)
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = string.Format("{0:F4}", dt.Rows[i]["OUTQTY"].ToString());
                                if (GrdStockLedger.Rows.Count > 2)
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
                                }
                                else
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
                                }
                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightCyan;
                            }
                            else
                            {
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
                            }

                        }
                        SW.SWRowHeaderNoComp(GrdStockLedger);
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Opening Qty");
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "In Qty");
                        GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Out Qty");
                        //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 12);
                        //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 13);


                        //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";
                        double STkQty = (Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString())) - Convert.ToDouble((GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]).ToString());
                        //GrdStockLedger.Rows.Add();
                        //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "CLOSING QUANTITY";
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = STkQty;
                        //GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 14);
                        GrdStockLedger.AutoSizeCols();
                    }
                }
                else if (TxtLocationCode.Text != "" && cmbCategory.Text != "")
                {
                    GrdStockLedger.Cols.Count = 16;
                    dt = BL.SelectStockLedger(TxtLocationCode.Text, "", TxtFrom.Text, TxtTo.Text, "BetweenDates", MdlAuto.StrAccYear, "", cmbCategory.Text);
                    //GrdStockLedger.DataSource = dt;
                    GrdStockLedger[0, 1] = "Trans. Type";
                    GrdStockLedger[0, 2] = "Voucher";
                    GrdStockLedger[0, 3] = "Trans. No";
                    GrdStockLedger[0, 4] = "Trans. Date";
                    GrdStockLedger[0, 5] = "GRN No";
                    GrdStockLedger[0, 6] = "Item Code";
                    GrdStockLedger[0, 7] = "Customer PartNo";
                    GrdStockLedger[0, 8] = "Item Name";

                    GrdStockLedger[0, 9] = "Vendor Code";
                    GrdStockLedger[0, 10] = "Vendor Name";

                    GrdStockLedger[0, 11] = "Opening Qty";
                    GrdStockLedger[0, 12] = "Inward Qty";
                    GrdStockLedger[0, 13] = "Outward Qty";
                    GrdStockLedger[0, 14] = "Closing Qty";

                    GrdStockLedger.Cols[11].Visible = false;
                    GrdStockLedger.Cols[1].Visible = true;
                    GrdStockLedger.Cols[2].Visible = true;
                    GrdStockLedger.Cols[3].Visible = true;
                    GrdStockLedger.Cols[4].Visible = true;
                    GrdStockLedger.Cols[5].Visible = true;
                    GrdStockLedger.Cols[12].Visible = true;
                    GrdStockLedger.Cols[14].Visible = true;
                    GrdStockLedger.Cols[15].Visible = false;

                    CellStyle cs = GrdStockLedger.Styles.Add("First");
                    cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
                    GrdStockLedger.Rows[0].Style = cs;

                    //double itemIn;
                    //double itemOut;
                    //double itemClose;
                    //itemIn = 0;
                    //itemOut = 0;
                    //itemClose = 0;
                    //string issueitemCode = string.Empty;
                    //string oldissueitemCode = string.Empty;
                    //string CloseItemCode = string.Empty;
                    int OPENQTY = 0;
                    double INQTY = 0;
                    double OUTQTY = 0;
                    string PrevItemCode = "";
                    string CurrentItemCode = "";
                    GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    if (dt.Rows.Count > 0)
                    {
                        LblNoRecordFound.Visible = false;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            CurrentItemCode = dt.Rows[i]["ItemCode"].ToString();
                            if (i == 0)
                            {
                                //CurrentItemCode = dt.Rows[i]["ItemCode"].ToString();
                                PrevItemCode = dt.Rows[i]["ItemCode"].ToString();
                            }


                            if (PrevItemCode != CurrentItemCode)
                            {
                                GrdStockLedger.Rows.Add();
                                SW.SWRowHeaderNoComp(GrdStockLedger);
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = INQTY;
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = OUTQTY;
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = (INQTY - OUTQTY);
                                GrdStockLedger.AutoSizeCols();
                                GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.DarkGray;
                                PrevItemCode = CurrentItemCode;
                                INQTY = 0;
                                OUTQTY = 0;
                                i = i - 1;
                            }
                            else
                            {
                                GrdStockLedger.Rows.Add();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 1] = dt.Rows[i]["Transtype"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 2] = dt.Rows[i]["VoucherType"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 3] = dt.Rows[i]["TransNo"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 5] = dt.Rows[i]["GrnNo"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = Convert.ToString(dt.Rows[i]["VendorCode"]);
                                GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = Convert.ToString(dt.Rows[i]["VendorName"]);

                                if (Convert.ToDouble(dt.Rows[i]["OPENQTY"]) > 0)
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", dt.Rows[i]["OPENQTY"].ToString());
                                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightSeaGreen;
                                    INQTY = INQTY + Convert.ToDouble(dt.Rows[i]["OPENQTY"].ToString());
                                }
                                else
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                                }
                                if (GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] == "")
                                {
                                    if (Convert.ToDouble(dt.Rows[i]["INQTY"]) > 0)
                                    {

                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = string.Format("{0:F4}", dt.Rows[i]["INQTY"].ToString());
                                        if (GrdStockLedger.Rows.Count > 2)
                                        {
                                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
                                            INQTY = INQTY + Convert.ToDouble(dt.Rows[i]["INQTY"].ToString());
                                        }
                                        else
                                        {
                                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]));
                                        }
                                        GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightGreen;
                                    }
                                    else
                                    {
                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = "";
                                    }
                                }
                                if (Convert.ToDouble(dt.Rows[i]["OUTQTY"]) > 0)
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = string.Format("{0:F4}", dt.Rows[i]["OUTQTY"].ToString());
                                    if (GrdStockLedger.Rows.Count > 2)
                                    {
                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 2, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
                                        OUTQTY = OUTQTY + Convert.ToDouble(dt.Rows[i]["OUTQTY"].ToString());
                                    }
                                    else
                                    {
                                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = string.Format("{0:F4}", Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14]) - Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]));
                                    }
                                    GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.LightCyan;
                                }
                                else
                                {
                                    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "";
                                }
                            }

                            //SW.SWRowHeaderNoComp(GrdStockLedger);
                            //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Opening Qty");
                            //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "In Qty");
                            //GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Out Qty");
                            ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = itemIn.ToString();
                            ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = itemOut.ToString();
                            ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 4] = "TOTAL";
                            //double STkQty = (Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11].ToString()) + Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12].ToString())) - Convert.ToDouble((GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]).ToString());
                            ////GrdStockLedger.Rows.Add();
                            ////GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = "CLOSING QUANTITY";
                            //GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = STkQty;
                            ////GrdStockLedger.Subtotal(AggregateEnum.Sum, 0, 0, 14);
                            // GrdStockLedger.AutoSizeCols();
                        }

                        GrdStockLedger.Rows.Add();
                        SW.SWRowHeaderNoComp(GrdStockLedger);
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = INQTY;
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = OUTQTY;
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = (INQTY - OUTQTY);
                        GrdStockLedger.AutoSizeCols();
                        GrdStockLedger.Rows[GrdStockLedger.Rows.Count - 1].StyleNew.BackColor = Color.DarkGray;
                    }
                }
            }
            else if (CmbRptType.Text == "Cummulative")
            {
                GrdStockLedger.Cols.Count = 15;
                DataTable OpenQty = new DataTable();
                DataTable InQty = new DataTable();
                DataTable OutQty = new DataTable();
                DataTable Rate = new DataTable();


                dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", MdlAuto.StrAccYear, "", "");
                Rate = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate", MdlAuto.StrAccYear, "", "");
                GrdStockLedger[0, 1] = "Trans. Type";
                GrdStockLedger.Cols[1].Visible = false;
                GrdStockLedger.Cols[2].Visible = false;
                GrdStockLedger.Cols[3].Visible = false;
                GrdStockLedger.Cols[4].Visible = false;
                GrdStockLedger.Cols[5].Visible = false;
                GrdStockLedger.Cols[9].Visible = true;
                GrdStockLedger.Cols[12].Visible = true;
                GrdStockLedger.Cols[13].Visible = true;
                GrdStockLedger.Cols[14].Visible = true;
                GrdStockLedger[0, 6] = "Item Code";
                GrdStockLedger[0, 7] = "Customer PartNo";
                GrdStockLedger[0, 8] = "Item Name";
                GrdStockLedger[0, 9] = "Opening Qty";
                GrdStockLedger[0, 10] = "Inward Qty";
                GrdStockLedger[0, 11] = "Outward Qty";
                GrdStockLedger[0, 12] = "Closing Qty";
                GrdStockLedger[0, 13] = "Rate";
                GrdStockLedger[0, 14] = "Amount";
                //  GrdStockLedger[0, 12] = "Stock Value";

                CellStyle cs = GrdStockLedger.Styles.Add("First");
                cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
                GrdStockLedger.Rows[0].Style = cs;
                GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                if (dt.Rows.Count > 0)
                {

                    LblNoRecordFound.Visible = false;
                    string UOM = "";
                    double Weight = 0.00;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdStockLedger.Rows.Add();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["CustomerPartNo"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = dt.Rows[i]["OPENQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = dt.Rows[i]["INQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = dt.Rows[i]["OUTQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = dt.Rows[i]["CLOSEQTY"].ToString();
                        var Results = from row in Rate.AsEnumerable()
                                      where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }

                        if (Found.Rows.Count > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = Found.Rows[0]["Rate"];
                            UOM = Convert.ToString(Found.Rows[0]["PurchaseUom"]);
                            if (Convert.ToString(Found.Rows[0]["WeightQty"]) != "")
                            {
                                Weight = Convert.ToDouble(Found.Rows[0]["WeightQty"]);
                            }
                            else
                            {
                                Weight = 0.00;
                            }

                        }
                        else
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "0.00";
                            UOM = "";
                            Weight = 0.00;
                        }

                        //if (UOM.ToUpper().Trim() == "KGS" || UOM.ToUpper().Trim() == "KG")
                        //{
                        //    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Weight * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
                        //}
                        //else
                        //{
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
                        // }
                    }
                    SW.SWRowHeaderNoComp(GrdStockLedger);
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 9, "Opening Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 10, "In Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Out Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Closing Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Rate");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Amount");
                    // GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Stock Value");
                    GrdStockLedger.AutoSizeCols();
                }
            }
            else if (CmbRptType.Text == "All")
            {
                GrdStockLedger.Cols.Count = 15;
                DataTable OpenQty = new DataTable();
                DataTable InQty = new DataTable();
                DataTable OutQty = new DataTable();
                DataTable Rate = new DataTable();


                dt = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "All", MdlAuto.StrAccYear, "All", cmbCategory.Text);
                Rate = BL.SelectStockLedger(TxtLocationCode.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, "Rate", MdlAuto.StrAccYear, "All", cmbCategory.Text);
                GrdStockLedger[0, 1] = "Trans. Type";
                GrdStockLedger.Cols[1].Visible = false;
                GrdStockLedger.Cols[2].Visible = false;
                GrdStockLedger.Cols[3].Visible = false;
                GrdStockLedger.Cols[4].Visible = false;
                GrdStockLedger.Cols[5].Visible = false;
                GrdStockLedger.Cols[9].Visible = true;
                GrdStockLedger.Cols[12].Visible = true;
                GrdStockLedger.Cols[13].Visible = true;
                GrdStockLedger.Cols[14].Visible = true;
                GrdStockLedger[0, 6] = "Item Code";
                GrdStockLedger[0, 7] = "Customer PartNo";
                GrdStockLedger[0, 8] = "Item Name";
                GrdStockLedger[0, 9] = "Opening Qty";
                GrdStockLedger[0, 10] = "Inward Qty";
                GrdStockLedger[0, 11] = "Outward Qty";
                GrdStockLedger[0, 12] = "Closing Qty";
                GrdStockLedger[0, 13] = "Rate";
                GrdStockLedger[0, 14] = "Amount";
                //  GrdStockLedger[0, 12] = "Stock Value";

                CellStyle cs = GrdStockLedger.Styles.Add("First");
                cs.Font = new Font(GrdStockLedger.Font, FontStyle.Bold);
                GrdStockLedger.Rows[0].Style = cs;
                GrdStockLedger.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                if (dt.Rows.Count > 0)
                {

                    LblNoRecordFound.Visible = false;
                    string UOM = "";
                    double Weight = 0.00;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdStockLedger.Rows.Add();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 7] = dt.Rows[i]["CustomerPartNo"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 9] = dt.Rows[i]["OPENQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 10] = dt.Rows[i]["INQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 11] = dt.Rows[i]["OUTQTY"].ToString();
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12] = dt.Rows[i]["CLOSEQTY"].ToString();
                        var Results = from row in Rate.AsEnumerable()
                                      where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }

                        if (Found.Rows.Count > 0)
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = Found.Rows[0]["Rate"];
                            UOM = Convert.ToString(Found.Rows[0]["PurchaseUom"]);
                            if (Convert.ToString(Found.Rows[0]["WeightQty"]) != "")
                            {
                                Weight = Convert.ToDouble(Found.Rows[0]["WeightQty"]);
                            }
                            else
                            {
                                Weight = 0.00;
                            }

                        }
                        else
                        {
                            GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13] = "0.00";
                            UOM = "";
                            Weight = 0.00;
                        }

                        //if (UOM.ToUpper().Trim() == "KGS" || UOM.ToUpper().Trim() == "KG")
                        //{
                        //    GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Weight * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
                        //}
                        //else
                        //{
                        GrdStockLedger[GrdStockLedger.Rows.Count - 1, 14] = Math.Round(Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 13]) * Convert.ToDouble(GrdStockLedger[GrdStockLedger.Rows.Count - 1, 12]), 2);
                        // }
                    }
                    SW.SWRowHeaderNoComp(GrdStockLedger);
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 9, "Opening Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 10, "In Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Out Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Closing Qty");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 13, "Rate");
                    GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 14, "Amount");
                    // GrdStockLedger.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Stock Value");
                    GrdStockLedger.AutoSizeCols();
                }
            }
            else
            {
                LblNoRecordFound.Visible = true;
            }
        }

        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);

                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            CmbRptType.SelectedIndex = -1;
            cmbCategory.SelectedIndex = -1;
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtSub.Clear();
            TxtSupCode.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdStockLedger.Rows.Count = 1;
            //FillItems();
            TxtSub.Focus();
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            GrdStockLedger.Rows.Count = 1;
        }

        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdStockLedger.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        
        private void TxtSubName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //FillItems();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtSub_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    FillItems();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtTo.Focus();
                        }

                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        TxtTo.Focus();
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDateNew(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            TxtFrom.Focus();
                        }

                        if (SW.SWValidateDateNew(TxtFrom.Text) == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDateNew(TxtFrom.Text) == false)
            {
             ///   TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "" && TxtTo.Text != "")
                {
                    if (SW.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                    //FillItems();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    FillItems();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockLedger");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            //if (TxtFrom.Text != "" && TxtTo.Text != "")
            //{
            //    if (SW.SWValidateDateNew(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            //    {
            //        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    }
                
            //}
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "" && TxtTo.Text != "")
            {
                if (SW.SWValidateDateNew(TxtFrom.Text) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                }
                
            }
        }

        private void CmbRptType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbRptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRptType.Text == "Ledger Details")
            {
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            else
            {
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            /// FillItems();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                FillItems();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
    }
}



            
      