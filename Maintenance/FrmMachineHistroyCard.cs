using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmMachineHistroyCard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DT = new DataTable();
        DataSet ds = new DataSet();
        public FrmMachineHistroyCard()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMachineHistroyCard_Load(object sender, EventArgs e)
        {
            // SW.SWFormColor(this);
            // SW.SWLabelColor(this);
            CmbType.SelectedIndex = -1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void FrmMachineHistroyCard_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMachineHistroyCard_FormClosing(object sender, FormClosingEventArgs e)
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text != "")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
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
                    if (CmbType.Text != "")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MachineCard");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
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
            label2.Visible = false;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        if (CmbType.Text == "Break Down")
                        {
                            SW.SWComSearch("select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_MBDMaintainanceHD b where a.LocationCode=b.LocationCode  and b.AccYear='" + MdlAuto.StrAccYear + "' and (select COUNT(itemcode)from Tbl_MBDMaintainanceHD where ItemCode =b.ItemCode) >1", "Location", "b.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_MBDMaintainanceHD b where a.LocationCode=b.LocationCode  and b.AccYear='" + MdlAuto.StrAccYear + "'", "Location", "b.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Item":
                        if (CmbType.Text == "Break Down")
                        {
                            SW.SWComSearch("select distinct b.ItemCode,a.ItemName from Tbl_MainTypeDt a,Tbl_MBDMaintainanceHD b where a.ItemCode=b.ItemCode and  b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode='" + TxtLocationCode.Text + "'  and (select COUNT(itemcode)from Tbl_MBDMaintainanceHD where ItemCode =b.ItemCode) >1", "Item", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct b.ItemCode,a.ItemName from Tbl_MainTypeDt a,Tbl_MBDMaintainanceHD b where a.ItemCode=b.ItemCode and  b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode='" + TxtLocationCode.Text + "' and (select COUNT(itemcode)from Tbl_MBDMaintainanceHD where ItemCode =b.ItemCode) =1", "Item", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        GrdPOFlx.Rows = 1;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        //  GrdPOFlx.Rows = 1;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text == "Break Down")
                {
                    LoadBreakDown();
                }
                else if (CmbType.Text == "One Time BreakDown")
                {
                    LoadMaintennance();
                }
                else
                {
                    MessageBox.Show("Please Choose Type ");
                }
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPOFlx.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdPOFlx.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            CmbType.SelectedIndex = -1;
            GrdPOFlx.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }
        public void LoadBreakDown()
        {
            try
            {
                GrdPOFlx.Cols = 16;
                GrdPOFlx.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectMachineCard(TxtLocationCode.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BreakDown");
                if (dt.Rows.Count > 0)
                {
                    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPOFlx.Tree.Style = TreeStyleFlags.None;

                    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                    GrdPOFlx[0, 0] = "SL No";
                    GrdPOFlx[0, 1] = "Machine Code";
                    GrdPOFlx[0, 2] = "Machine Name";
                    GrdPOFlx[0, 3] = " Maintenance Category Code";
                    GrdPOFlx[0, 4] = " Maintenance Category Name";
                    GrdPOFlx[0, 5] = "BreakDown Hours";
                    GrdPOFlx[0, 6] = "Service Hours";
                    GrdPOFlx[0, 7] = "Waiting for Spares(Hr)";
                    GrdPOFlx[0, 8] = "Waiting for Maintain(Hr)";
                    GrdPOFlx[0, 9] = "Spare Code";
                    GrdPOFlx[0, 10] = "Spare Name";
                    GrdPOFlx[0, 11] = "Spare Qty";
                    GrdPOFlx[0, 12] = "Rate";
                    GrdPOFlx[0, 13] = "MTTF";
                    GrdPOFlx[0, 14] = "MTTR";
                    GrdPOFlx[0, 15] = "MTBF";
                    GrdPOFlx.set_ColHidden(11, false);
                    GrdPOFlx.set_ColHidden(12, false);
                    GrdPOFlx.set_ColHidden(13, false);
                    GrdPOFlx.set_ColHidden(14, false);
                    GrdPOFlx.set_ColHidden(15, false);

                    int j = 0;

                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx[i, 1] = dt.Rows[j]["ItemCode"].ToString();
                        GrdPOFlx[i, 2] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 3] = dt.Rows[j]["MainCode"].ToString();
                        GrdPOFlx[i, 4] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[j]["MainCode"].ToString());
                        GrdPOFlx[i, 5] = dt.Rows[j]["TotalDownTime"].ToString();
                        GrdPOFlx[i, 6] = SW.SWGet_Name("ServiceHours", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 7] = SW.SWGet_Name("WaitingHrsForSpares", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 8] = SW.SWGet_Name("WaitingHrsForMaintain", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 9] = dt.Rows[j]["SpareCode"].ToString();
                        GrdPOFlx[i, 10] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 11] = SW.SWGet_Name("Qty", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 12] = SW.SWGet_Name("Rate", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 14] = Convert.ToDouble(dt.Rows[j]["MTTR"]).ToString("0.00");                       
                        GrdPOFlx[i, 13] = Convert.ToDouble(dt.Rows[j]["MTTF"]).ToString("0.00");
                        GrdPOFlx[i, 15] = Convert.ToDouble(dt.Rows[j]["MTBF"]).ToString("0.00");

                        //if (i > 1)
                        //{
                        //    string b = Convert.ToDateTime(dt.Rows[j - 1]["FinalDate"]).ToString("dd/MM/yyyy");
                        //    string a = Convert.ToDateTime(dt.Rows[j]["EntryDate"]).ToString("dd/MM/yyyy");
                        //    DateTime ReqDate = DateTime.Parse(a + " " + Convert.ToString(dt.Rows[j]["BDTime"]));
                        //    DateTime FinalDate = DateTime.Parse(b + " " + Convert.ToString(dt.Rows[j]["FinalTime"]));

                        //    TimeSpan t = ReqDate - FinalDate;
                        //    Double Hours = t.TotalHours;

                        //    String TotalHours = Convert.ToString(Hours);

                        //    double Tot = Convert.ToDouble(TotalHours);
                        //    double ItemCount = Convert.ToDouble(dt.Rows[j]["ItemCount"].ToString());

                        //    double z = Tot / ItemCount;

                        //     TotalHours = z.ToString();


                        //    if (TotalHours.Contains(".") == true)
                        //    {

                        //    }
                        //    else
                        //    {
                        //        TotalHours = TotalHours + ".0";
                        //    }

                        //    string[] Hrs;
                        //    Hrs = TotalHours.Split(".".ToCharArray());

                        //    Double Mins = 0.00;
                        //    Mins = (Convert.ToDouble("." + Hrs[1]) * 60);


                        //    String Minutes = "";
                        //    Double MM = 0.00;
                        //    if ((Mins < 10) && (Mins >= 0))
                        //    {
                        //        Minutes = "0" + Convert.ToString(Mins);
                        //        MM = Math.Round(Convert.ToDouble(Minutes), 0);
                        //        GrdPOFlx[i, 13] = Hrs[0] + ":0" + MM;
                        //    }
                        //    else
                        //    {
                        //        GrdPOFlx[i, 13] = Hrs[0] + ":" + Math.Round(Mins, 0);
                        //    }


                        //    //string[] Final;
                        //    //string Time = GrdPOFlx[i, 13].ToString();
                        //    //Final = Time.Split(":".ToCharArray());

                        //    //string[] Start;
                        //    //string Time2 = GrdPOFlx[i, 14].ToString();
                        //    //Start = Time2.Split(":".ToCharArray());

                        //    //double s = Convert.ToDouble(Final[0]) + Convert.ToDouble(Start[0]);
                        //    //double s1 = Convert.ToDouble(Final[1]) + Convert.ToDouble(Start[1]);
                        //    //double s2 = s + s1;
                        //    //GrdPOFlx[i, 15] = s2.ToString();
                        //}
                        //else
                        //{
                        //    GrdPOFlx[i, 13] = "0:00";
                        //    GrdPOFlx[i, 15] = "0:00";
                        //}


                      //  GrdPOFlx[i, 15] = dt.Rows[j]["MTBF"].ToString();
                        j++;
                    }
                    GrdPOFlx.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdPOFlx);



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadMaintennance()
        {
            try
            {
                GrdPOFlx.Cols = 13;
                GrdPOFlx.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectMachineCard(TxtLocationCode.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "Maintennance");
                if (dt.Rows.Count > 0)
                {
                    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPOFlx.Tree.Style = TreeStyleFlags.None;

                    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                    GrdPOFlx[0, 0] = "SL No";
                    GrdPOFlx[0, 1] = "Machine Code";
                    GrdPOFlx[0, 2] = "Machine Name";
                    GrdPOFlx[0, 3] = " Maintenance Category Code";
                    GrdPOFlx[0, 4] = " Maintenance Category Name";
                    GrdPOFlx[0, 5] = "BreakDown Hours";
                    GrdPOFlx[0, 6] = "Service Hours";
                    GrdPOFlx[0, 7] = "Waiting for Spares(Hr)";
                    GrdPOFlx[0, 8] = "Waiting for Maintain(Hr)";
                    GrdPOFlx[0, 9] = "Spare Code";
                    GrdPOFlx[0, 10] = "Spare Name";
                    GrdPOFlx[0, 11] = "Spare Qty";
                    GrdPOFlx[0, 12] = "Rate";
                    GrdPOFlx.set_ColHidden(11, false);
                    GrdPOFlx.set_ColHidden(12, false);

                    int j = 0;

                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx[i, 1] = dt.Rows[j]["ItemCode"].ToString();
                        GrdPOFlx[i, 2] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 3] = dt.Rows[j]["MainCode"].ToString();
                        GrdPOFlx[i, 4] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[j]["MainCode"].ToString());
                        GrdPOFlx[i, 5] = dt.Rows[j]["TotalDownTime"].ToString();
                        GrdPOFlx[i, 6] = SW.SWGet_Name("ServiceHours", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 7] = SW.SWGet_Name("WaitingHrsForSpares", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 8] = SW.SWGet_Name("WaitingHrsForMaintain", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 9] = dt.Rows[j]["SpareCode"].ToString();
                        GrdPOFlx[i, 10] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 11] = SW.SWGet_Name("Qty", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 12] = SW.SWGet_Name("Rate", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        j++;
                    }
                    GrdPOFlx.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdPOFlx);



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            GrdPOFlx.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }


        }
    }
}
