using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSpare : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;

        SqlConnection con;
        DataTable dt = new DataTable();

        private static string Maintencategory,ItemCode = "";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        public FrmSpare()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmSpare_Load(object sender, EventArgs e)
        {
            try
            {
                new FormBorderizer(this.Controls);
                SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                SW.SWFormButtonStatus(this, "Save");
                StrAction = "Save";
                SW.SWRowHeaderNocomp(GVSpare);
                SW.SWRowHeaderNocomp(GrdType);
                //lblsparecode.Visible = true;                
                cmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                lblPageDesc.Visible = false;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid1");
                GVSpare.Cols[7].Editor = this.textBox1;
                TxtMaintenanceType.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }
       
        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                if (SW.ChkRepeatDataTwo("Tbl_MSpareHd", "MainCode", Maintencategory, "MacCode", ItemCode) == false)
                {
                    TxtMaintenanceType.Text = "";
                    TxtMachineCode.Text = "";
                    return;
                }
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = ItemCode;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MacCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SpareSpecification", typeof(String)));
            DtData.Columns.Add(new DataColumn("Make", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("LeadTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("ExpectedLife", typeof(String)));
            DtData.Columns.Add(new DataColumn("PointOfApplication", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(String)));
            for (int i = 1; i < GVSpare.Rows.Count ; i++)
            {
                DRow = DtData.NewRow();
                DRow["MacCode"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(GVSpare[i,"ItemCode"]);
                DRow["SpareSpecification"] = Convert.ToString(GVSpare[i, "SpareSpecification"]);
                DRow["Make"] = Convert.ToString(GVSpare[i, "Make"]);
                DRow["ActualQty"] = Convert.ToString(GVSpare[i, "ActualQty"]);
                DRow["LeadTime"] = Convert.ToString(GVSpare[i, "LeadTime"]);
                DRow["ExpectedLife"] = Convert.ToString(GVSpare[i, "ExpectedLife"]);
                DRow["PointOfApplication"] = Convert.ToString(GVSpare[i, "PointOfApplication"]);
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.MSpare(ItemCode, Maintencategory, 
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate);
            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GVSpare .Rows.Count=1;
                GVSpare.Rows.Count = 2;
                SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtMachineCode  .Focus();
                FillGrid("FillGrid1");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Spare":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "SPARE", "Spare", "", "", "", "", "", "", "", "", "");
                        break;
                    case "MACSPARE":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "MACSPARE", "MACSPARE", "", "", "", "", "", "", "", "", "");
                        break;
                    case "MainType":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "MAINTYPEMASTER", "MainType", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Item":
                        SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMSELECTSPMAP", "Item", Maintencategory, "", "", "", "", "", "", "", "");
                        break;                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Item":
                        ItemCode = FrmViewNew.listvar;
                        TxtMachineCode.Text = FrmViewNew.ListSubVar;
                        GVSpare.Focus();                      
                        break;                    
                    case "MACSPARE":
                        TxtSMachineCode.Text = FrmViewNew.listvar;
                        break;
                    case "Spare":
                        int CurRow = GVSpare.RowSel;
                        if (SW.SWFlexGridCheckReapted(GVSpare, FrmViewNew.listvar, 1))
                        {
                            GVSpare[CurRow, 1] = FrmViewNew.listvar;
                            GVSpare[CurRow, 2] = FrmViewNew.ListSubVar;
                            GVSpare[CurRow, 5] = FrmViewNew.ListSubVar1;
                            GVSpare[CurRow, 6] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show(" Item Code Already Exists", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GVSpare);
                        break;
                    case "MainType":
                        Maintencategory = FrmViewNew.listvar;
                        TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", FrmViewNew.listvar);                                                       
                        TxtMachineCode.Focus();
                        break;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }        

        private void GVSpare_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                }
                if (e.KeyCode == Keys.F2)
                {
                    LblDelRow.Visible = true;
                    if (GVSpare.Rows.Count > 1)
                    {
                        SW.C1RowDelete(GVSpare);
                        SW.SWRowHeaderNocomp(GVSpare);
                    }
                }
                if (GVSpare.ColSel == 3)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = GVSpare.RowSel;
                        int Col = GVSpare.ColSel;

                        GVSpare.Clear(ClearFlags.Content, Row, Col);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GVSpare);
                    SW.SWRowHeaderNocomp(GVSpare);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GVSpare, GVSpare.Cols.Count, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GVSpare.ColSel == 1)
                    {
                        Callsearch("Spare");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String MacCode,String MainCategory)
        {
            try
            {
                GVSpare.Rows.Count = 1;
                dt = BL.SelectMSpare(MacCode, "SelectHd", "", "", MainCategory);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        TxtMachineCode.Text = dt.Rows[i]["MacCode"].ToString();
                        TxtMachineName.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["MacCode"].ToString());
                        Maintencategory = dt.Rows[i]["MainCode"].ToString();
                        TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());                            
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string MacCode,String MainCategory)
        {
            try
            {
                GVSpare.Rows.Count = 1;
                dt = BL.SelectMSpare(MacCode, "SelectDt", "", "",MainCategory);
                if (dt.Rows.Count > 0)
                {
                    GVSpare.Rows.Count = 1;
                    for (int i = 0; i <= dt.Rows.Count -1; i++)
                    {
                        GVSpare.Rows.Add();
                        GVSpare[i + 1, "ItemCode"] = dt.Rows[i]["ItemCode"].ToString();
                        GVSpare[i + 1, "ItemName"] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GVSpare[i + 1, "MinimumQty"] = SW.SWGet_Name("MinStockQty", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GVSpare[i + 1, "MaximumQty"] = SW.SWGet_Name("MaxStockQty", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GVSpare[i + 1, "SpareSpecification"] = dt.Rows[i]["SpareSpecification"].ToString();
                        GVSpare[i + 1, "Make"] = dt.Rows[i]["Make"].ToString();
                        GVSpare[i + 1, "ActualQty"] = dt.Rows[i]["ActualQty"].ToString();
                        GVSpare[i + 1, "LeadTime"] = dt.Rows[i]["LeadTime"].ToString();
                        GVSpare[i + 1, "ExpectedLife"] = dt.Rows[i]["ExpectedLife"].ToString();
                        GVSpare[i + 1, "PointOfApplication"] = dt.Rows[i]["PointOfApplication"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GVSpare);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid(String Event)
        {
            GrdType.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            if (Event == "FillGrid1")
            {
                dt = BL.SelectMSpare("", "FillGrid1", CurrentPageIndex.ToString(), cmbPageSize.Text,"");
            }
            else if (Event == "FillGrid")
            {
                dt = BL.SelectMSpare("", "FillGrid", "", "","");
            }
            else
            {
                dt = BL.SelectMSpare("MacCode", "FillGrid", "", "","");
            }
            FillData(dt);   
        }


        private void FillData(DataTable dt)
        {
            GrdType.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdType[i + 1, "MacCode"] = dt.Rows[i]["Sparecode"].ToString();
                    GrdType[i + 1, "MachineName"] = dt.Rows[i]["Sparename"].ToString();
                        //SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["MacCode"].ToString());
                    //Maintencategory = dt.Rows[i]["MainCode"].ToString();
                    //GrdType[i + 1, "MainCode"] = SW.SWGet_Name("MainName","Tbl_MainType","MainCode",dt.Rows[i]["MainCode"].ToString());
                    //GrdType[i + 1,6] = dt.Rows[i]["MainCode"].ToString();

                }
            }
        }

        private void FrmSpare_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }


        private void GVSpare_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GVSpare.ColSel == 1)
                {
                    Callsearch("Spare");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                    FrmV.Show(this);
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GVSpare_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNocomp(GVSpare);
        }

        private void FrmSpare_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSMachineCode .Clear();
                FillGrid("FillGrid");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSpareCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MACSPARE");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSpareCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSpareCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MACSPARE");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                    FrmV.ShowDialog(this);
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

        private void TxtSSpareCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (StrAction == "Save")
                    {
                        Callsearch("MACSPARE");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                        FrmV.ShowDialog(this);
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSpareCode_Leave(object sender, EventArgs e)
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

        private void FrmSpare_Activated(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if (SW.ValidateForm(this)) 
                    {
                        if (SW.SWFlxGridValidate(GVSpare))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
                else
                {
                    StrAction = "Update";
                    
                    //else
                    //{
                        StrAction = "Update";
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWFlxGridValidate(GVSpare))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }
                        }
                    //}
                }

                //if (TxtMaintenanceType.Text == "")
                //{
                //    MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMaintenanceType.Focus();
                //}
                //else if (TxtMachineCode.Text == "")
                //{
                //    MessageBox.Show("Machine Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMachineCode.Focus();
                //}
                
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GVSpare .Rows.Count =1;
                    GVSpare.Rows.Count = 2;
                    StrAction = "Save";
                    TxtMachineCode.Focus();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrl.SelectedTab.Text == "Edit")
                {
                    FillGrid("");
                    if (GrdType.Rows.Count > 1)
                    {
                        BtnSubmit.Text = "&Update";
                        StrAction = "Save";
                        FillGrid("FillGrid1");
                        cmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        FillGrid("FillGrid1");
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        //GVSpare.Rows.Count = 1;
                        //GVSpare.Rows.Count = 2;
                    }
                    else
                    {
                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        cmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        GVSpare.Rows.Count = 1;
                        GVSpare.Rows.Count = 2;
                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GVSpare.Rows.Count = 1;
                        GVSpare.Rows.Count = 2;
                        TxtMaintenanceType.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        private void GVSpare_Click(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
            LblDelRow.Visible = true;
            LblDelRow.Visible = false;
        }

        private void GVSpare_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
            LblDelRow.Visible = false;
            LblDelRow.Visible = false;
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex = 1;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }    
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(TxtPageNo.Text, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                }

            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("FillGrid1");
                }
                else
                {
                    MessageBox.Show(" Maximum pages are " + this.TotalPage + "");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMSpare("", "FillGrid","", "","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }
        }

        private void cmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            groupBox1.Visible = true;
            CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdType.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                            FrmSpare_Activated("", e);
                            //StrAction = "Update";
                            //BtnSubmit.Text = "&Update";
                            ItemCode = Convert.ToString(GrdType[selectedRow, 1]);
                            Maintencategory = Convert.ToString(GrdType[selectedRow, 6]);
                            TxtMaintenanceType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", Maintencategory);
                            if (!SW.ChkReverseData("This Item Code", "Tbl_MBDMaintainanceHD", "ItemCode", ItemCode, "", "", "BreakDown Maintenance"))
                            {
                                BtnSubmit.Enabled = false;
                            }
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update"; 
                            DisplayHeaderTable(ItemCode, Maintencategory);
                            DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]), Convert.ToString(GrdType[selectedRow, 6]));
                            TbCtrl.SelectedTab = Add;
                            TxtMachineCode.Focus();
                            //SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdType.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Maintenance", "Spare Mapping");
                            FrmSpare_Activated("", e);
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}
                            if (SW.ChkReverseData("This Item Code", "Tbl_MBDMaintainanceHD", "ItemCode", Convert.ToString(GrdType[selectedRow, 1]), "", "", "BreakDown Maintenance"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String DItemcode = Convert.ToString(GrdType[selectedRow, 1]);
                                    String DMainCode = Convert.ToString(GrdType[selectedRow, 6]);
                                    //string TempMainCode = SW.SWGet_Name("MainCode", "Tbl_MSpareHd", "MainCode", DMainCode);
                                    //string TempItemCode = SW.SWGet_NameTwo("MacCode", "Tbl_MSpareHd", "MacCode", DItemcode, "MainCode", DMainCode);
                                    //if (DMainCode + DItemcode == TempMainCode + TempItemCode)
                                    //{
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectMSpare(Convert.ToString(GrdType[selectedRow, 1]), "Delete", "", "", Convert.ToString(GrdType[selectedRow, 6]));
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                        SW.SWCntrlsClear(this);
                                        GVSpare.Rows.Count = 1;
                                        //this.CurrentPageIndex = 1;
                                        TxtPageNo.Text = CurrentPageIndex.ToString();
                                        this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";                                        
                                        cmbPageSize.SelectedIndex = 1;
                                        cmbPageSize.SelectedIndex = 0;
                                        FillGrid("FillGrid1");
                                        GVSpare.Rows.Count = 1;
                                        SW.SWCntrlsClear(this);
                                        SW.SWFormButtonStatus(this, "Save");
                                        if (GVSpare.Rows.Count > 1)
                                        {
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = false;
                                        }
                                        else
                                        {
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;

                                        }
                                    //}
                                    //else
                                    //{
                                    //    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    //    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    //    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                    //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    //    cmbPageSize.SelectedIndex = 0;
                                    //    FillGrid("FillGrid1");
                                    //}
                                }                                
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GVSpare_MouseClick(object sender, MouseEventArgs e)
        {
          
        }

        private void GVSpare_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if ((GVSpare.MouseCol > 0) && (GVSpare.MouseRow > 0))
                {
                    //if (TxtMaintenanceType.Text != "")
                    //{
                        if (GVSpare.ColSel == 1)
                        {
                            Callsearch("Spare");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                            FrmV.Show(this);
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Maintenance type Shoud not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //    TxtMaintenanceType.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }   
        }

        private void TxtMaintenanceType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                FrmV.Show(this);
            }
            
        }

        private void TxtMaintenanceType_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyDown = (int)Keys.F1;
            if ((int)e.KeyCode == KeyDown)
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtMaintenanceType_Enter(object sender, EventArgs e)
        {
            LblMain.Visible = true;
        }

        private void TxtMaintenanceType_Leave(object sender, EventArgs e)
        {
            LblMain.Visible = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMachineCode.Text != "")
                {
                    GrdType.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectMSpare(TxtSMachineCode.Text, "TextChanged", "", "","");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType[i + 1, "MacCode"] = dt.Rows[i]["Sparecode"].ToString();
                            //GrdType[i + 1, "MainCode"] = dt.Rows[i]["Sparename"].ToString();
                            GrdType[i + 1, "MachineName"] = dt.Rows[i]["Sparename"].ToString();
                                //SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["MacCode"].ToString());                            
                            //GrdType[i + 1, "MainCode"] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());                            
                            //GrdType[i + 1, 6] = dt.Rows[i]["MainCode"].ToString();
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (StrAction == "Save")
                {
                    if (TxtMaintenanceType.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select The  Maintenance Category Name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        TxtMaintenanceType.Focus();
                    }
                }
            }
                e.Handled = true;
            //else
            //{
            //    e.Handled = true;
            //}
        }

        private void TxtMaintenanceType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                    FrmV.Show(this);
                }
            }
            else
            {
                e.Handled = true;
            }
        }

        private void GVSpare_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = GVSpare.Row;
            if (GVSpare.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Spare");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                    FrmV.Show(this);
                }
            }
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyDown = (int)Keys.F1;
            if ((int)e.KeyCode == KeyDown)
            {
                if (StrAction == "Save")
                {                    
                    if (TxtMaintenanceType.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select The  Maintenance Category Name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        TxtMaintenanceType.Focus();
                    }                    
                }
            }
            //else
            //{
                e.SuppressKeyPress = false;
                e.Handled = true;
            //}
        }

        private void TxtMachineCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtMachineCode.ReadOnly = false;
                LblItem.Visible = true;
            }
            else
            {
                TxtMachineCode.ReadOnly = true;
            }
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (TxtMaintenanceType.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Sparelist");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Select The Maintenance Category Name", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    TxtMaintenanceType.Focus();
                }
            }
        }

        private void TxtMachineCode_Validated(object sender, EventArgs e)
        {
            if (TxtMachineCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_MSpareHd", "MainCode",TxtMaintenanceType.Text, "MacCode", TxtMachineCode.Text) == false)
                    {
                        TxtMachineCode.Text = "";
                        TxtMaintenanceType.Text = "";
                        TxtMachineCode.Focus();
                    }
                }
            }
        }

        private void TxtMachineCode_Leave(object sender, EventArgs e)
        {
            LblItem.Visible = false;
        }

        private void BtnSubmit_Validated(object sender, EventArgs e)
        {
            if ((TxtMaintenanceType.Text != "") && (TxtMachineCode.Text != ""))
            {
                if (StrAction == "&Submit")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_MSpareHd", "MainCode", TxtMaintenanceType.Text, "MacCode", TxtMachineCode.Text) == false)
                    {
                        TxtMaintenanceType.Text = "";
                        TxtMachineCode.Text = "";
                        return;
                    }
                }
            }
        }

        private void GVSpare_Enter(object sender, EventArgs e)
        {
            //if (TxtMaintenanceType.Text == "")
            //{
            //    MessageBox.Show("Maintenance Category Name Should Not Be Empty", SW.strCompanyName);
            //    TxtMaintenanceType.Focus();
            //}
            //if (TxtMachineCode.Text == "")
            //{
            //    MessageBox.Show("Item Name Should Not Be Empty", SW.strCompanyName);
            //    TxtMachineCode.Focus();
            //}
            LblHelp1.Visible = true;
            LblInsRow.Visible = true;
            LblDelRow.Visible = false;
        }

    }
}
