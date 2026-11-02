using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmGRNGateInwardPendRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        DataTable dt = new DataTable(); 
        public FrmGRNGateInwardPendRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmGRNGateInwardPendRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmGRNGateInwardPendRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGRNGateInwardPendRpt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {

                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location" :
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,Tbl_GateInward b,UserLocation c where a.LocationCode=b.LocationCode and a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GateInward" :
                    string str = "select distinct a.InwardNo,a.InwardDate from Tbl_GateInward a where IsNull(PreClosed,0) = 0 and InwardNo not in (Select GateInwardNo from ViwGateInwardWithDate where GrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "') and LocationCode='" + TxtLocationCode.Text + "'  and a.AccYear='" + MdlAuto.StrAccYear + "' and InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtVendorCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "a.VendorCode=" + "'" + TxtVendorCode.Text + "'";
                        }
                    SW.SWComSearch(str, "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Gate Inward No", "Gate Inward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Vendor" :
                    string str1 = "select distinct a.VendorCode,a.VendorName,a.VendorType from Tbl_GateInward a where IsNull(PreClosed,0) = 0 and InwardNo not in (Select GateInwardNo from ViwGateInwardWithDate where GrnDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "') and LocationCode='" + TxtLocationCode.Text + "'  and a.AccYear='" + MdlAuto.StrAccYear + "' and InwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtInwardno.Text != "")
                        {
                            str1 = str1+" " + "and" + " " + "a.InwardNo=" + "'" + TxtInwardno.Text + "'";
                        }
                    SW.SWComSearch(str1, "Vendor", "a.VendorCode", "a.VendorName", this, "where", "Vendor Code", "Vendor Name","Desc", "a.VendorType", "Vendor Type", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {  
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "GateInward":
                    TxtInwardno.Text = FrmView.listvar;                    
                    break;
                case "Vendor":
                    TxtVendorCode.Text = FrmView.listvar;
                    TxtVendorName.Text = FrmView.ListSubVar;
                    break;                
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                    FrmV.Show(this);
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
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtInwardno, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                    
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("GateInward");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            TxtInwardno.Clear();
                        }
                    }                
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {                        
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("GateInward");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                                FrmV.Show(this);
                            }
                            e.Handled = true;                                                
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtInwardno.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                    
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                        FrmV.Show(this);                                        
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtVendorCode, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {                    
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Vendor");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }                        
                        e.Handled = true;
                        TxtVendorCode.Clear();
                    }                
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        Callsearch("Vendor");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNGateInwardPendingRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtVendorCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexGRNInward.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexGRNInward.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexGRNInward.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);            
            dt.Rows.Clear();
            FlexGRNInward.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LoadGRNGateInwardPending();
            }
            else
            {
                MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        private void LoadGRNGateInwardPending()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    FlexGRNInward.Cols = 14;
                    FlexGRNInward.Rows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = BL.SelectGRNGateInwardRpt(TxtLocationCode.Text, TxtInwardno.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtVendorCode.Text, "BtnProcess");
                    if (dtM.Rows.Count > 0)
                    {
                        FlexGRNInward.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexGRNInward.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        FlexGRNInward.AllowMerging = AllowMergingEnum.RestrictCols;
                        FlexGRNInward.AllowDragging = AllowDraggingEnum.Both;
                        FlexGRNInward.AllowFreezing = AllowFreezingEnum.Both;

                        FlexGRNInward[0, 0] = "SL No";
                        FlexGRNInward[0, 1] = "Location Code";
                        FlexGRNInward[0, 2] = "AccYear";
                        FlexGRNInward[0, 3] = "Inward No";
                        FlexGRNInward[0, 4] = "Inward Date";                        
                        FlexGRNInward[0, 5] = "Vendor Type";
                        FlexGRNInward[0, 6] = "Vendor Code";
                        FlexGRNInward[0, 7] = "Vendor Name";
                        FlexGRNInward[0, 8] = "Item Code";
                        FlexGRNInward[0, 9] = "Item Name";
                        FlexGRNInward[0, 10] = "Customer PartNo";
                        FlexGRNInward[0, 11] = "Inward Qty";
                        FlexGRNInward[0, 12] = "Avg Rate";
                        FlexGRNInward[0, 13] = "Amount";

                        FlexGRNInward.set_ColWidth(0, 50);
                        FlexGRNInward.set_ColWidth(1, 75);
                        FlexGRNInward.set_ColWidth(2, 75);
                        FlexGRNInward.set_ColWidth(3, 200);
                        FlexGRNInward.set_ColWidth(4, 100);
                        FlexGRNInward.set_ColWidth(5, 100);
                        FlexGRNInward.set_ColWidth(6, 100);
                        FlexGRNInward.set_ColWidth(7, 250);
                        FlexGRNInward.set_ColWidth(8, 100);
                        FlexGRNInward.set_ColWidth(9, 200);
                        FlexGRNInward.set_ColWidth(10, 100);
                        FlexGRNInward.set_ColWidth(11, 100);
                        FlexGRNInward.set_ColWidth(12, 100);
                        FlexGRNInward.set_ColWidth(13, 100);



                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            FlexGRNInward.Rows = FlexGRNInward.Rows + 1;
                            FlexGRNInward[FlexGRNInward.Rows - 1, 1] = dtM.Rows[i]["LocationCode"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 2] = dtM.Rows[i]["AccYear"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 3] = dtM.Rows[i]["InwardNo"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 4] = Convert.ToDateTime(dtM.Rows[i]["InwardDate"]).ToString("dd-MM-yyyy");
                            FlexGRNInward[FlexGRNInward.Rows - 1, 5] = dtM.Rows[i]["VendorType"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 6] = dtM.Rows[i]["VendorCode"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 7] = dtM.Rows[i]["VendorName"].ToString();

                            FlexGRNInward[FlexGRNInward.Rows - 1, 8] = dtM.Rows[i]["Itemcode"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 9] = SW.SWGet_Name("ItemName","Tbl_itemHd","ItemCode",dtM.Rows[i]["Itemcode"].ToString());
                            FlexGRNInward[FlexGRNInward.Rows - 1, 10] = SW.SWGet_Name("CustomerPartNo", "Tbl_itemHd", "ItemCode", dtM.Rows[i]["Itemcode"].ToString());
                            FlexGRNInward[FlexGRNInward.Rows - 1, 11] = dtM.Rows[i]["InwardQty"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 12] = dtM.Rows[i]["Rate"].ToString();
                            FlexGRNInward[FlexGRNInward.Rows - 1, 13] = (Convert.ToDouble(dtM.Rows[i]["InwardQty"].ToString())* Convert.ToDouble(dtM.Rows[i]["Rate"].ToString())).ToString("F2");
                            j++;
                        }
                        SW.SWRowHeaderNocomp(FlexGRNInward);
                    }
                }
                else
                {
                    MessageBox.Show("Please Select the LocationCode");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
