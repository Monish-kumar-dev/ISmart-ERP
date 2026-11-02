using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmFGListRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();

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
        public FrmFGListRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmFGListRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(FlexFGList);
                FlexFGList.Rows.Count = 1;
                TxtLocCode.Focus();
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
                            if (TxtLocCode.Text != "")
                            {
                                SW.SWComSearch("Select distinct a.ItemCode,b.ItemName  from ViwFinalStock a,Tbl_ItemHd b where a.ItemCode=b.Itemcode and  b.SerialNoApplicable='Yes' and a.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }                       
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        private void FrmFGListRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWFormButtonStatus(this, "EXIT");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmFGListRpt_Activated(object sender, EventArgs e)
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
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

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FGStock");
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

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                FlexFGList.Rows.Count = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlexFGList.Rows.Count = 1;
            dt = BL.SelectFGList(TxtLocCode.Text, TxtItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                FlexFGList.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                FlexFGList.Rows.Count = 1;
                FlexFGList.Rows.Fixed = 1;
                FlexFGList.Cols.Count = 8;

                //set merging, dragging and freezing permissions
                FlexFGList.AllowMerging = AllowMergingEnum.RestrictCols;
                FlexFGList.AllowDragging = AllowDraggingEnum.Both;
                FlexFGList.AllowFreezing = AllowFreezingEnum.Both;

                FlexFGList[0, 0] = "";
                FlexFGList[0, 1] = "Item Code";
                FlexFGList[0, 2] = "Item Name";
                FlexFGList[0, 3] = "MFG Location";
                FlexFGList[0, 4] = "Batch pfx";
                FlexFGList[0, 5] = "Start";
                FlexFGList[0, 6] = "End";
                FlexFGList[0, 7] = "Qty";

                FlexFGList.Rows[0].AllowMerging = true;
                FlexFGList.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexFGList.ExtendLastCol = true;
                FlexFGList.Tree.Style = TreeStyleFlags.CompleteLeaf;
                FlexFGList.Tree.Column=1;
                FlexFGList.Tree.Sort(5,SortFlags.None, 1, 4);

                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    FlexFGList.Rows.Add();
                    FlexFGList[i, 1] = dt.Rows[i-1]["ItemCode"].ToString();
                    FlexFGList[i, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i-1]["ItemCode"].ToString());
                    FlexFGList[i, 3] = dt.Rows[i-1]["MfdPfx"].ToString();
                    FlexFGList[i, 4] = dt.Rows[i-1]["BatchPfx"].ToString();
                    FlexFGList[i, 5] = dt.Rows[i-1]["Startno"].ToString();
                    FlexFGList[i, 6] = dt.Rows[i-1]["StartEnd"].ToString();
                    FlexFGList[i, 7] = dt.Rows[i-1]["RangeValue"].ToString();

                }

                FlexFGList.Cols[1].Width = 130;
                FlexFGList.Cols[2].Width = 300;
                FlexFGList.Cols[3].Width = 150;
                FlexFGList.Cols[4].Width = 130;
                FlexFGList.Cols[5].Width = 130;
                FlexFGList.Cols[6].Width = 130;
                FlexFGList.Cols[7].Width = 150;
                FlexFGList.Subtotal(AggregateEnum.Clear);
                for (int c = 6; c < FlexFGList.Cols.Count; c++)
                {
                    FlexFGList.Subtotal(AggregateEnum.Sum, 0, 3, 7);
                    FlexFGList.SubtotalPosition = SubtotalPositionEnum.AboveData;
                }
                //FlexFGList.AutoSizeCols();
                //FlexFGList.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                //SW.SWRowHeaderNocomp(FlexFGList);
            }
        }

        private void BtnRef_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            FlexFGList.Rows.Count = 1;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexFGList.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = false;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexFGList.PrintGrid("FGLIST",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlexFGList.SaveExcel(sfd.FileName);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
        }

        private void BtnExpToPDF_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Pdf (*.Pdf)|*.pdf";
            if (sfd.ShowDialog() == DialogResult.OK)
            {

                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

    }
}
