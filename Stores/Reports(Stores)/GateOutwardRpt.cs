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
    public partial class GateOutwardRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public GateOutwardRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        string strLocation = "select distinct  a.LocationCode,c.LocationName from Tbl_GateOutwardHd a,Tbl_GateOutwardDt b,Tbl_Location  c where a.OutwardNo=b.OutwardNo and a.LocationCode=c.LocationCode and a.OutwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (CmbType.Text != "")
                        {
                            strLocation = strLocation + "and" + " " + "b.Type=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtVendorCode.Text != "")
                        {
                            strLocation = strLocation + "and" + " " + " b.Code=" + "'" + TxtVendorCode.Text + "'";
                        }
                        if (TxtOutwardNo.Text != "")
                        {
                            strLocation = strLocation + "and" + " " + "a.OutwardNo=" + "'" + TxtOutwardNo.Text + "'";
                        }
                        if (TxtTransNo.Text != "")
                        {
                            strLocation = strLocation + "and" + " " + "b.TransNo=" + "'" + TxtTransNo.Text + "'";
                        }
                        SW.SWComSearch(strLocation, "Location", "A.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                  case "Outward":
                        string str2 = "select distinct  a.OutwardNo,a.OutwardDate from Tbl_GateOutwardHd a,Tbl_GateOutwardDt b where a.OutwardNo=b.OutwardNo and  a.OutwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.Type=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtVendorCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + " b.Code=" + "'" + TxtVendorCode.Text + "'";
                        }
                        if (TxtTransNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.TransNo=" + "'" + TxtTransNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "Outward", "a.OutwardNo", "a.OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Vendor":
                        string str1 = "select distinct  b.Code,b.Name from Tbl_GateOutwardHd a,Tbl_GateOutwardDt b where a.OutwardNo=b.OutwardNo and  a.OutwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.Type=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtOutwardNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.OutwardNo=" + "'" + TxtOutwardNo.Text + "'";
                        }
                        if (TxtTransNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.TransNo=" + "'" + TxtTransNo.Text + "'";
                        }
                        SW.SWComSearch(str1, "Vendor", "b.Code", "b.Name", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "TransNo":
                        string str5 = "select distinct  b.TransNo,b.TransDate from Tbl_GateOutwardHd a,Tbl_GateOutwardDt b where a.OutwardNo=b.OutwardNo and  a.OutwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocationCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str5 = str5 + "and" + " " + "b.Type=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtOutwardNo.Text != "")
                        {
                            str5 = str5 + "and" + " " + "a.OutwardNo=" + "'" + TxtOutwardNo.Text + "'";
                        }
                        
                        if (TxtVendorCode.Text != "")
                        {
                            str5 = str5 + "and" + " " + " b.Code=" + "'" + TxtVendorCode.Text + "'";
                        }
                        SW.SWComSearch(str5, "TransNo", "b.TransDate", "b.Name", this, "where", "Trans Code", "Trans Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "Vendor":
                        TxtVendorCode.Text = FrmView.listvar;
                        TxtvendorName.Text = FrmView.ListSubVar;               
                        break;
                    case "Outward":
                        TxtOutwardNo.Text = FrmView.listvar;
                     
                        break;
                    case "TransNo":

                        TxtTransNo.Text = FrmView.listvar;

                        break;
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                FrmV.Show(this);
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdCustVsMon.Cols = 6;
            TxtVendorCode.Clear();
            TxtvendorName.Clear();
            TxtOutwardNo.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            GrdCustVsMon.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            CmbType.SelectedIndex = -1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //CmbMonth.SelectedIndex = 0;           
        }
       
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
               
                    GrdCustVsMon.Cols = 11;
                    GrdCustVsMon.Rows = 1;
                    GrdCustVsMon.FrozenCols = 3;
                    GrdCustVsMon.FrozenRows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectGateOutwardRpt(TxtLocationCode.Text, TxtVendorCode.Text, CmbType.Text, "GateOutwardReport",TxtOutwardNo.Text,TxtFrom.Text,TxtTo.Text,TxtTransNo.Text);
                    if (dtM.Rows.Count > 0)
                    {
                        GrdCustVsMon.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdCustVsMon.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdCustVsMon.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdCustVsMon.AllowDragging = AllowDraggingEnum.Both;
                        GrdCustVsMon.AllowFreezing = AllowFreezingEnum.Both;

                        GrdCustVsMon[0, 0] = "Type";
                        GrdCustVsMon[0, 1] = "Location Code";
                        GrdCustVsMon[0, 2] = "Outward No";
                        GrdCustVsMon[0, 3] = "Outward Date";
                        GrdCustVsMon[0, 4] = "Outward Qty";
                        GrdCustVsMon[0, 5] = "Trans No";
                        GrdCustVsMon[0, 6] = "Trans Date";
                        GrdCustVsMon[0, 7] = "Vendor Code";
                        GrdCustVsMon[0, 8] = "Vendor Name";
                        GrdCustVsMon[0, 9] = "Vehicle No";
                        GrdCustVsMon[0, 10] = "Driver Name";
                       

                        GrdCustVsMon.set_ColWidth(0, 150);
                        GrdCustVsMon.set_ColWidth(1, 100);
                        GrdCustVsMon.set_ColWidth(2, 200);
                        GrdCustVsMon.set_ColWidth(3, 100);
                        GrdCustVsMon.set_ColWidth(4, 100);
                        GrdCustVsMon.set_ColWidth(5, 200);
                        GrdCustVsMon.set_ColWidth(6, 100);
                        GrdCustVsMon.set_ColWidth(7, 100);
                        GrdCustVsMon.set_ColWidth(8, 200);
                        GrdCustVsMon.set_ColWidth(9, 100);
                        GrdCustVsMon.set_ColWidth(10, 150);

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdCustVsMon.Rows = GrdCustVsMon.Rows + 1;
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 0] = dtM.Rows[i]["GOType"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 1] = dtM.Rows[i]["LocationCode"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 2] = dtM.Rows[i]["OutwardNo"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 4] = dtM.Rows[i]["Qty"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 5] = dtM.Rows[i]["TransNo"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 6] =  Convert.ToDateTime(dtM.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 7] = dtM.Rows[i]["Code"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 8] = dtM.Rows[i]["Name"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 9] = dtM.Rows[i]["VehicleNo"].ToString();
                            GrdCustVsMon[GrdCustVsMon.Rows - 1, 10] = dtM.Rows[i]["DriverName"].ToString();
                            j++;
                        }
                    }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
          
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdCustVsMon.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCustVsMon.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdCustVsMon.PrintGrid("Invoice",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void CustomerVsMonthRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void CustomerVsMonthRpt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CustomerVsMonthRpt_Load(object sender, EventArgs e)
        {           
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            
        }

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtvendorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
             
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.ShowDialog(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtvendorName_Enter(object sender, EventArgs e)
        {
            lblhelp1.Visible = true;
        }

        private void TxtvendorName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                   
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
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

        private void TxtvendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
              
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
               
            }
            e.Handled = true;
        }

        private void TxtvendorName_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
          
        }

        private void TxtOutwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                    Callsearch("Outward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.ShowDialog(this);
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOutwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                        Callsearch("Outward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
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

        private void TxtOutwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {

                    Callsearch("Outward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
              
            }
            e.Handled = true;
        }

        private void TxtOutwardNo_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtOutwardNo_Leave(object sender, EventArgs e)
        {

            label5.Visible = false;
        }

        private void CmbType_Enter(object sender, EventArgs e)
        {
            CmbType.Items.Clear();
            DataTable DtFill = new DataTable();
            DtFill = Bl.SelectGateOutwardRpt(TxtLocationCode.Text, TxtVendorCode.Text, CmbType.Text, "GetType",TxtOutwardNo.Text,TxtFrom.Text,TxtTo.Text,TxtTransNo.Text);
            if (DtFill.Rows.Count > 0)
            {
                for (int i = 0; i < DtFill.Rows.Count; i++)
                {
                    CmbType.Items.Add(DtFill.Rows[i]["GOType"]);
                }
            }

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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TransNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {

                Callsearch("TransNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
            e.Handled = true;
        }

        private void TxtTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TransNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutwardRpt");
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
                MessageBox.Show(ex.Message.ToString());
            }




        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTo);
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
                MessageBox.Show(ex.Message.ToString());
            }




        }
    }
}
