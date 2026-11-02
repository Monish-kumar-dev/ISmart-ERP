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
    public partial class FrmItemStockTrns : Form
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

        public FrmItemStockTrns()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFormColor(this);
                //SW.SWLabelColor(this);
                dt.Rows.Clear();
                SW.SWRowHeaderNocomp(flxGrdRej);
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                //flxGrdRej.Rows.Count = 1;
                TxtLocCode.Focus();
                flxGrdRej.Cols[10].Visible = false;
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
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
                       
                         if (TxtLocCode.Text != "" && TxtMain.Text=="" && TxtSub.Text=="")
                            {
                                SW.SWComSearch("select DISTINCT ItemCode,ItemName from ViwItemStockTransRpt  where LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.ItemCode,a.ItemName from ViwItemStockTransRpt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.ItemCode,a.ItemName from ViwItemStockTransRpt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            } 
                            else if (TxtLocCode.Text != ""  && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.ItemCode,a.ItemName from ViwItemStockTransRpt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "ItemCode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
                        break;

                    case "MainGroup":
                       
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_MainGroup c  where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "")                            
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_MainGroup c  where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_MainGroup c  where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.MainGroup,c.MainGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_MainGroup c  where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.SubGroup='" + TxtSub.Text + "'", "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
                        break;

                    case "SubGroup":
                        
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,c.SubGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_ItemSubGroup c  where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and  a.Locationcode='" + TxtLocCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,c.SubGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_ItemSubGroup c  where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,c.SubGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_ItemSubGroup c  where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT b.SubGroup,c.SubGroupName from ViwItemStockTransRpt a,Tbl_ItemHd b,Tbl_ItemSubGroup c  where a.ItemCode=b.ItemCode and b.SubGroup=c.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and b.MainGroup='" + TxtMain.Text + "'", "SubGroup", "b.SubGroup", "c.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,b.LocationName from ViwItemStockTransRpt a,Tbl_Location b,UserLocation c where a.LocationCode = b.LocationCode and a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "MainGroup":
                        TxtMain.Text = FrmView.listvar;
                        
                        break;

                    case "SubGroup":
                        TxtSub.Text = FrmView.listvar;
                        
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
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
                LblHlp.Visible = false;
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

      

        private void GrdSubAssemply_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                
            }
            if ((int)e.KeyCode == keyCode)
            {
                e.SuppressKeyPress = false;
            }
            else if (e.KeyCode == Keys.F2)
            {
               
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                
            }
           
        }

        public void LoadReport(string ItemCode)
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt.Rows.Clear();
                flxGrdRej.Cols.Count = 17;
                //flxGrdRej.Rows.Count = 1;
                dt = BL.SelectItemStock(TxtLocCode.Text, TxtItemCode.Text, TxtMain.Text, TxtSub.Text, "BtnProcess");
                
                if (dt.Rows.Count > 0)
                {
                    flxGrdRej.DataSource = dt;

                    //int j = 0;
                    //for (int i = 1; i <= dt.Rows.Count; i++)
                    //{

                    //    flxGrdRej.Rows.Add();
                    //    flxGrdRej[i, 1] = dt.Rows[j]["ItemCode"].ToString();
                    //    flxGrdRej[i, 2] = dt.Rows[j]["ItemName"].ToString();
                    //    flxGrdRej[i, 3] = dt.Rows[j]["Opnstock"].ToString();
                    //    flxGrdRej[i, 4] = dt.Rows[j]["OrdQty"].ToString();
                    //    flxGrdRej[i, 5] = dt.Rows[j]["GrnQty"].ToString();
                    //    flxGrdRej[i, 6] = dt.Rows[j]["InspQty"].ToString();
                    //    flxGrdRej[i, 7] = dt.Rows[j]["AccQty"].ToString();
                    //    flxGrdRej[i, 8] = dt.Rows[j]["ReqQty"].ToString();
                    //    flxGrdRej[i, 9] = dt.Rows[j]["IssQty"].ToString();
                    //    flxGrdRej[i, 11] =dt.Rows[j]["InIssQty"].ToString();
                    //    flxGrdRej[i, 12] = dt.Rows[j]["ProdQty"].ToString();
                    //    flxGrdRej[i, 13] = dt.Rows[j]["MainStock"].ToString();
                    //    flxGrdRej[i, 14] = dt.Rows[j]["SCStock"].ToString();
                    //    flxGrdRej[i, 15] = dt.Rows[j]["ReworkStk"].ToString();
                    //    flxGrdRej[i, 16] = dt.Rows[j]["ScrapStk"].ToString();

                    //    //flxGrdRej[i, 10] = ((Convert.ToDouble(dt.Rows[j]["InIssQty"])) - (Convert.ToDouble(dt.Rows[j]["ProdQty"])));
                    //    j++;
                    //}
                }
                flxGrdRej.AutoSizeCols();
                SW.SWRowHeaderNocomp(flxGrdRej);
                //SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SubTotal()
        {
            double OutQty = 0.00, InnQty = 0.00, TotalQty = 0.00;
            for (int i = 1; i < flxGrdRej.Rows.Count; i++)
            {

                InnQty = Convert.ToDouble(flxGrdRej[i, 9]);
                OutQty = Convert.ToDouble(flxGrdRej[i, 11]);
                TotalQty = InnQty - OutQty;
                flxGrdRej[i, 11] = TotalQty.ToString().Substring(0);
            }
           
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport(TxtLocCode.Text);
            flxGrdRej.Cols[10].Visible = false;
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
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
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtMain.Clear();
            TxtSub.Clear();
            dt.Rows.Clear();
            //flxGrdRej.Rows.Count = 1;
            CmbExport.Text = "Excel";
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }


        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (CmbExport.Text == "Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    
                    flxGrdRej.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                    flxGrdRej.Cols[10].Visible = false;
                   
                }
            }
        }

        private void TxtMain_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtMain.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtMain.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSub.Clear();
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSub.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_TextChanged(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_TextChanged(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                //flxGrdRej.Rows.Count = 1;
                CmbExport.Text = "Excel";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemStockTrns");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
    }
}



            
      