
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
    public partial class FrmGateOutward : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        private int Release = 8;
        int IncNo;

        public FrmGateOutward()
        {
            InitializeComponent();
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_GateOutwardHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtOutwardNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtOutwardDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtOutwardDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtOutwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {


            if (BtnSubmit.Text == "&Submit")
            {

                StrAction = "Save";

            }
            else
            {

                StrAction = "Update";

            }
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SetFunctionalrights("Stores", "Gate Outward");
                SW.SWFormButtonStatus(this, StrAction);
                BtnSubmit.Text = "&Submit";
                GridRelease.Enabled = true;
                if (SW.ValidateForm(this))
                {
                    int Count = 0;
                    int RowCount = GridRelease.Rows.Count;
                    int j = 0, i = 0;
                    while (j < RowCount - 1)
                    {
                        if (Convert.ToBoolean(GridRelease[j + 1, 10]) != true)
                        {
                            Count = Count + 1;
                            j = j + 1;
                        }
                        else
                        {
                            j = j + 1;
                        }
                    }
                    if (RowCount != Count + 1)
                    {
                        while (i < RowCount - 1)
                        {
                            if (Convert.ToBoolean(GridRelease[i + 1, 10]) != true)
                            {
                                GridRelease.Rows.Remove(GridRelease.Rows[i + 1]);
                                RowCount = GridRelease.Rows.Count;
                                SW.SWRowHeaderNocomp(GridRelease);
                            }
                            else
                            {
                                i = i + 1;
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Any one to Approval");
                        GridRelease.Col = 10;
                        return;
                    }
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        //DisplayLock();
                    }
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

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("OutwardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Name", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("Flag", typeof(string)));
            DtData.Columns.Add(new DataColumn("Slno", typeof(string)));

            for (int i = 0; i < GridRelease.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["OutwardNo"] = Convert.ToString(com);
                DRow["Type"] = Convert.ToString(GridRelease[i + 1, 1]);
                DRow["TransNo"] = Convert.ToString(GridRelease[i + 1, 2]);
                DRow["TransDate"] = Convert.ToString(GridRelease[i + 1, 3]);
                DRow["Code"] = Convert.ToString(GridRelease[i + 1, 4]);
                DRow["Name"] = Convert.ToString(GridRelease[i + 1, 5]);
                DRow["Quantity"] = Convert.ToString(GridRelease[i + 1, 6]);
                if (Convert.ToBoolean(GridRelease[i + 1, 10]) == true)
                {
                    DRow["Flag"] = Convert.ToInt32(GridRelease[i + 1, 10]);
                }
             
                DRow["Slno"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.GateOutward(com, TxtOutwardDate.Text, TxtOutwardNo.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            TxtLocationCode.Text, TxtRemarks.Text, FlagType, DtAllocate,TxtvehicleNo.Text,TxtdriverName.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridRelease.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                //DisplayLock();
                CmbType.Text = "Select";
                SW.SetFunctionalrights("Stores", "Gate Outward");
                SW.SWFormButtonStatus(this, StrAction);
                label1.Enabled = true;
                CmbType.Enabled = true;
                label3.Enabled = true;
                TxtvendorName.Enabled = true;
                lblhelp1.Enabled = true;
                BtnGet.Enabled = true;
                BtnRefresh.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Stores", "Gate Outward");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GridRelease.Rows.Count = 1;
                //DisplayLock();
                SW.SWCntrlsClear(this);
                CmbType.Text = "Select";
                label1.Enabled = true;
                CmbType.Enabled = true;
                label3.Enabled = true;
                TxtvendorName.Enabled = true;
                lblhelp1.Enabled = true;
                BtnGet.Enabled = true;
                BtnRefresh.Enabled = true;

            }

            
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                GridRelease.Rows.Count = 1;
                if (CmbType.Text == "") CmbType.Text = "Select";
                DataTable DT = BL.SelectGateOutward(MdlAuto.StrAccYear, TxtLocationCode.Text, TxtVendorCode.Text, CmbType.Text, "Get", TxtFrom.Text, TxtTo.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridRelease.Rows.Add();
                        GridRelease[i + 1, 1] = DT.Rows[i]["GOType"].ToString();
                        GridRelease[i + 1, 2] = DT.Rows[i]["TransNo"].ToString();
                        GridRelease[i + 1, 3] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                        GridRelease[i + 1, 4] = DT.Rows[i]["Code"].ToString();
                        GridRelease[i + 1, 5] = DT.Rows[i]["Name"].ToString();
                        GridRelease[i + 1, 6] = DT.Rows[i]["Qty"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GridRelease);
                }
            }
            else
            {
                MessageBox.Show("Please select the Location",SW.strCompanyName);
                return;
            }
        }

        private void DisplayLock()
        {
            GridRelease.Rows.Count = 1;
            DataTable DT = BL.SelectGateOutward("", TxtLocationCode.Text, "", "", "Outward", TxtFrom.Text, TxtTo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridRelease.Rows.Add();
                    GridRelease[i + 1, 1] = DT.Rows[i]["GOType"].ToString();
                    GridRelease[i + 1, 2] = DT.Rows[i]["TransNo"].ToString();
                    GridRelease[i + 1, 3] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    GridRelease[i + 1, 4] = DT.Rows[i]["Code"].ToString();
                    GridRelease[i + 1, 5] = DT.Rows[i]["Name"].ToString();
                    GridRelease[i + 1, 6] = DT.Rows[i]["Qty"].ToString();
                }
                SW.SWRowHeaderNocomp(GridRelease);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GridRelease.Rows.Count = 1;
            TxtvendorName.Clear();
            TxtVendorCode.Clear();
            TxtLocationCode.Clear();
            CmbType.Text = "Select";
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM ViwGateOutward A,Tbl_Location B where A.LocationCode = B.LocationCode", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Vendor":
                        string strQuery = "Select distinct Code,Name from ViwGateOutward where 1=1 ";
                        if (TxtLocationCode.Text != "")
                        {
                            strQuery += " and LocationCode='" + TxtLocationCode.Text + "'";
                        }
                        if (CmbType.Text != "" && CmbType.Text != "Select") 
                        {
                            strQuery += " and GOType='" + CmbType.Text + "'";
                        }
                        SW.SWComSearch(strQuery, "Vendor", "Code", "Name", this, "where", "Code", "Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location1":
                        string str = "SELECT distinct A.LocationCode,B.LocationName FROM Tbl_GateOutwardHd A,Tbl_Location B,Tbl_GateOutwarddt c where A.LocationCode = B.LocationCode and a.OutwardNo=c.OutwardNo ";
                        if (txtVendorName1.Text != "Press F1 For Choose")
                        {
                            str += " and c.Code='" + txtVendorName1.Text + "'";
                        }
                        SW.SWComSearch(str, "Location1", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Vendor1":
                        string str1 = "SELECT distinct c.Code,c.Name FROM Tbl_GateOutwardHd A,Tbl_GateOutwarddt c where a.OutwardNo=c.OutwardNo and  a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        if (txtLocation1.Text != "Press F1 For Choose")
                        {
                            str1 += " and a.LocationCode='" + txtLocation1.Text + "'";
                        }

                        if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                        {
                            str1 += " and a.OutwardNo='" + TxtSCostCenterCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "Vendor1", "c.Code", "c.Name", this, "where", "Code", "Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "GateOutward":
                        string str2 = "select distinct a.OutwardNo,a.OutwardDate from Tbl_GateOutwardHd a,Tbl_GateOutwarddt b where a.OutwardNo=b.OutwardNo and a.AccYear='" + MdlAuto.StrAccYear + "'   and a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtVendorName1.Text != "Press F1 For Choose")
                        {
                            str2 = str2 + "and" + " " + "b.Code=" + "'" + TxtsVendorCode.Text + "'";
                        }

                        if (txtLocation1.Text != "Press F1 For Choose")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "GateOutward", "a.OutwardNo", "a.OutwardDate", this, "where", " Outward No", "Outward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "GateOutwardLocation":
                        string str3 = "select distinct a.LocationCode, b.LocationName from Tbl_GateOutwardHd A,tbl_Location b,Tbl_GateOutwarddt c  where a.locationcode=b.locationCode and a.OutwardNo=c.OutwardNo and a. AccYear='" + MdlAuto.StrAccYear + "'   and a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (txtVendorName1.Text != "Press F1 For Choose")
                        {
                            str3 = str3 + "and" + " " + "c.Code=" + "'" + TxtsVendorCode.Text + "'";
                        }

                        if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                        {
                            str3 = str3 + "and" + " " + "a.OutwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "GateOutwardLocation", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "GateOutwardVendor":
                        string str4 = "select distinct b.Code,b.Name from Tbl_GateOutwardHd a,Tbl_GateOutwardDt b where  a.AccYear='" + MdlAuto.StrAccYear + "'   and a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                       if (txtLocation1.Text != "Press F1 For Choose")
                        {
                            str4 = str4 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                        }
                        if (TxtSCostCenterCode.Text != "Press F1 For Choose")
                        {
                            str4 = str4 + "and" + " " + "a.OutwardNo=" + "'" + TxtSCostCenterCode.Text + "'";
                        }

                        SW.SWComSearch(str4, "GateOutwardVendor", "b.Code", "b.Name", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        CodeGen();
                        break;
                    case "Vendor":
                        TxtVendorCode.Text = FrmView.listvar;
                        TxtvendorName.Text = FrmView.ListSubVar;
                        break;

                    case "Location1":
                        txtLocation1.Text = FrmView.listvar;
                        txtLocation1.ForeColor = Color.Black;
                        break;

                    case "Vendor1":
                        txtVendorName1.Text = FrmView.listvar;
                        break;
                    case "GateOutward":
                        TxtSCostCenterCode.Text = FrmView.listvar;
                        TxtSCostCenterCode.ForeColor = Color.Black;
                        break;
                    case "GateOutwardLocation":
                        TxtsLocationCode.Text = FrmView.listvar;
                        txtLocation1.Text = FrmView.ListSubVar;
                        txtLocation1.ForeColor = Color.Black;
                        break;
                    case "GateOutwardVendor":
                        TxtsVendorCode.Text = FrmView.listvar;
                        txtVendorName1.Text = FrmView.ListSubVar;
                        txtVendorName1.ForeColor = Color.Black;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void filter()
        {
            txtLocation1.ForeColor = Color.Gray;
            txtLocation1.Text = "Press F1 For Choose";
            this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
            this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
            TxtSCostCenterCode.ForeColor = Color.Gray;
            TxtSCostCenterCode.Text = "Press F1 For Choose";
            this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
            this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            txtVendorName1.ForeColor = Color.Gray;
            txtVendorName1.Text = "Press F1 For Choose";
            this.txtVendorName1.Leave += new System.EventHandler(this.txtVendorName1_Leave);
            this.txtVendorName1.Enter += new System.EventHandler(this.txtVendorName1_Enter);
        }
        private void TxtvendorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "Select")
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Select the Type");
                }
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
                    if (CmbType.Text != "Select")
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select the Type");
                    }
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
                if (CmbType.Text != "Select")
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Select the Type");
                }
            }
            e.Handled = true;
        }

        private void TxtvendorName_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void FrmGateOutward_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            //SW.SWGridColor(GridRelease);
            //SW.SWRowHeaderNo(GridRelease);
            //SW.SWGridColor(GrdEditGateOutwars);
            //SW.SWRowHeaderNo(GrdEditGateOutwars);
            SW.SetFunctionalrights("Stores", "Gate Outward");
            SW.SWFormButtonStatus(this, StrAction);
            CmbType.SelectedIndex = 0;
            //DisplayLock();
            //CodeGen();
            TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
               // DisplayLock();
            }
        }

        private void txtLocation1_TextChanged(object sender, EventArgs e)
        {
            //DisplayLock();
        }

        private void txtVendorName1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateOutwardVendor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtVendorName1_Enter(object sender, EventArgs e)
        {
            if (txtVendorName1.Text == "Press F1 For Choose")
            {
                txtVendorName1.Text = "";
                txtVendorName1.ForeColor = Color.Gray;
            }
        }

        private void txtVendorName1_Leave(object sender, EventArgs e)
        {
            if (txtVendorName1.Text.Length == 0)
            {
                txtVendorName1.Text = "Press F1 For Choose";
                txtVendorName1.ForeColor = Color.Gray;

            }
        }

        private void txtVendorName1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("GateOutwardVendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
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

        private void txtVendorName1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {

                Callsearch("GateOutwardVendor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtLocation1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateOutwardLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtLocation1_Enter(object sender, EventArgs e)
        {
            if (txtLocation1.Text == "Press F1 For Choose")
            {
                txtLocation1.Text = "";
                txtLocation1.ForeColor = Color.Gray;
            }
        }

        private void txtLocation1_Leave(object sender, EventArgs e)
        {
            if (txtLocation1.Text.Length == 0)
            {
                txtLocation1.Text = "Press F1 For Choose";
                txtLocation1.ForeColor = Color.Gray;

            }
        }

        private void txtLocation1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("GateOutwardLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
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

        private void txtLocation1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("GateOutwardLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }



        private void BtnGet1_Click(object sender, EventArgs e)
        {
            Emt();
            GrdEditGateOutwars.Rows.Count = 1;
            DataTable DT = BL.SelectGateOutward(TxtSCostCenterCode.Text, TxtsLocationCode.Text, TxtsVendorCode.Text, CmbType.Text, "select", TxtFrom.Text, TxtTo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdEditGateOutwars.Rows.Add();
                    GrdEditGateOutwars[i + 1, 1] = DT.Rows[i]["OutwardNo"].ToString();
                    GrdEditGateOutwars[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                    GrdEditGateOutwars[i + 1, 3] = DT.Rows[i]["Name"].ToString();
                }
                SW.SWRowHeaderNocomp(GridRelease);
            }
            sShow();
        }
        private void Emt()
        {
            if (TxtSCostCenterCode.Text == "Press F1 For Choose")
            {
                TxtSCostCenterCode.Text = "";
            }
            if (txtVendorName1.Text == "Press F1 For Choose")
            {
                txtVendorName1.Text = "";
            }
            if (txtLocation1.Text == "Press F1 For Choose")
            {
                txtLocation1.Text = "";
            }
        }
        private void sShow()
        {
            if (TxtSCostCenterCode.Text == "")
            {
                TxtSCostCenterCode.ForeColor = Color.Gray;
                TxtSCostCenterCode.Text = "Press F1 For Choose";
                this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
                this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            }
            if (txtLocation1.Text == "")
            {
                txtLocation1.ForeColor = Color.Gray;
                txtLocation1.Text = "Press F1 For Choose";
                this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
                this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
            }
            if (txtVendorName1.Text == "")
            {
                txtVendorName1.ForeColor = Color.Gray;
                txtVendorName1.Text = "Press F1 For Choose";
                this.txtVendorName1.Leave += new System.EventHandler(this.txtVendorName1_Leave);
                this.txtVendorName1.Enter += new System.EventHandler(this.txtVendorName1_Enter);
            }

        }
        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                fillGrid();
                filter();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
            }
        }

        private void fillGrid()
        {
            DataTable DT = BL.SelectGateOutward(MdlAuto.StrAccYear, txtLocation1.Text,TxtsVendorCode.Text, CmbType.Text, "FillGrid", TxtFrom.Text, TxtTo.Text);
            GrdEditGateOutwars.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdEditGateOutwars.Rows.Add();
                    GrdEditGateOutwars[i + 1, 1] = DT.Rows[i]["OutwardNo"].ToString();
                    GrdEditGateOutwars[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                    GrdEditGateOutwars[i + 1, 3] = DT.Rows[i]["Name"].ToString();
                }

                SW.SWRowHeaderNocomp(GridRelease);
            }
        }

        private void GrdEditGateOutwars_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdEditGateOutwars.ColSel == 4)
            {
                int selectedRow = GrdEditGateOutwars.Row;
                SW.SetFunctionalrights("Stores", "Gate Outward");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
              

                DisplayHd(Convert.ToString(GrdEditGateOutwars[selectedRow, 1]));
                DisplayDt(Convert.ToString(GrdEditGateOutwars[selectedRow, 1]));
                //SW.SWFormButtonStatus(this, "Update");
                //TxtSupCode.Focus();
                label1.Enabled = false;
                CmbType.Enabled = false;
                label3.Enabled = false;
                TxtvendorName.Enabled = false;
                lblhelp1.Enabled = false;
                BtnGet.Enabled = false;
                BtnRefresh.Enabled = false;
                tabControl1.SelectedTab = Add;
                GrdEditGateOutwars.Col = 1;
            }
            else if (GrdEditGateOutwars.ColSel == 5)
            {
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectGateOutward(Convert.ToString(GrdEditGateOutwars[GrdEditGateOutwars.Row, 1]),MdlAuto.StrUserName, "", "", "delete", TxtFrom.Text, TxtTo.Text);
                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(Dt);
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
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                    filter();
                    fillGrid();

                }
            }
        }

        private void txtVendorName1_TextChanged(object sender, EventArgs e)
        {

        }
        private void DisplayHd(String OutwardNo)
        {
            DataTable Dt = BL.SelectGateOutward(OutwardNo, TxtLocationCode.Text, TxtvendorName.Text, CmbType.Text, "SelectHd", TxtFrom.Text, TxtTo.Text);
            if (Dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                int Count = TxtLocationCode.TextLength;
                string[] no = OutwardNo.Split('/');

                TxtOutwardNo.Text = no[0].Substring(Count);

               // TxtOutwardNo.Text = Dt.Rows[0]["OutwardNo"].ToString();

                TxtOutwardDate.Text =Convert.ToDateTime( Dt.Rows[0]["OutwardDate"]).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Dt.Rows[0]["AccYear"].ToString();
                TxtvehicleNo.Text = Dt.Rows[0]["VehicleNo"].ToString();
                TxtdriverName.Text = Dt.Rows[0]["driverName"].ToString();

            }
        }
        private void DisplayDt(String Location)
        {
            GridRelease.Rows.Count = 1;
            DataTable DT = BL.SelectGateOutward(Location, TxtLocationCode.Text, "", "", "SelectDt", TxtFrom.Text, TxtTo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridRelease.Rows.Add();
                    GridRelease[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                    CmbType.Text = DT.Rows[i]["Type"].ToString();
                    GridRelease[i + 1, 2] = DT.Rows[i]["TransNo"].ToString();
                    GridRelease[i + 1, 3] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    GridRelease[i + 1, 4] = DT.Rows[i]["Code"].ToString();
                    GridRelease[i + 1, 5] = DT.Rows[i]["Name"].ToString();
                    GridRelease[i + 1, 6] = DT.Rows[i]["OutwardQty"].ToString();
                    TxtvendorName.Text = DT.Rows[i]["Name"].ToString();
                    GridRelease[i + 1, 10] = Convert.ToBoolean(1);
                }
                SW.SWRowHeaderNocomp(GridRelease);
              
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            TxtSCostCenterCode.Clear();
            txtLocation1.Clear();
            txtVendorName1.Clear();
            fillGrid();
            filter();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
        }

        private void TxtSCostCenterCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GateOutward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                FrmV.ShowDialog(this);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCostCenterCode.Text == "Press F1 For Choose")
            {
                TxtSCostCenterCode.Text = "";
                TxtSCostCenterCode.ForeColor = Color.Gray;
            }
            
        }

        private void TxtSCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateOutward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                        FrmV.ShowDialog(this);
                        CodeGen();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateOutward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateOutward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void TxtSCostCenterCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCostCenterCode.Text.Length == 0)
            {
                TxtSCostCenterCode.Text = "Press F1 For Choose";
                TxtSCostCenterCode.ForeColor = Color.Gray;

            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length <= 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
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

        private void TxtTo_Enter(object sender, EventArgs e)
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
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP3.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (Dtp6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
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

        private void FrmGateOutward_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtvendorName_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdEditGateOutwars_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdEditGateOutwars);
            GrdEditGateOutwars.Select(1, 1);
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {
                TxtOutwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GridRelease.Rows.Count = 1;
            }
        }

        private void GridRelease_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedRow = GridRelease.Row;
            if (selectedRow >= 1)
            {
                String Type = "";
                if (GridRelease.ColSel == 7)
                {
                    Type = Convert.ToString(GridRelease[selectedRow, 1]);
                    if (Type == "Subcontractor DC")
                     {
                         String DCNo = Convert.ToString(GridRelease[selectedRow, 2]);
                         FrmSubDc SCDC = new FrmSubDc(DCNo);
                         SCDC.Dock = DockStyle.None;
                         SCDC.Location = new Point(1, 0);
                         SCDC.StartPosition = FormStartPosition.CenterParent;
                         SCDC.Show();
                         SCDC.call();
                         SCDC.BringToFront();
                     }
                    else if (Type == "Returnable DC")
                    {
                        String RetDC = Convert.ToString(GridRelease[selectedRow, 2]);
                        frmRetDc RDC = new frmRetDc(RetDC);
                        RDC.Dock = DockStyle.None;
                        RDC.Location = new Point(1, 0);
                        RDC.StartPosition = FormStartPosition.CenterParent;
                        RDC.Show();
                        RDC.call();
                        RDC.BringToFront();
                    }
                    else if (Type == "Invoice")
                    {
                        String Invoice = Convert.ToString(GridRelease[selectedRow, 2]);
                        frmInvoice Inv = new frmInvoice(Invoice);
                        Inv.Dock = DockStyle.None;
                        Inv.Location = new Point(1, 0);
                        Inv.StartPosition = FormStartPosition.CenterParent;
                        Inv.Show();
                        Inv.call();
                    
                        Inv.BringToFront();
                    }
                }
            }
        }

        
    }
}
