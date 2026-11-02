using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmItemSpec : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        String ItemSpec = "";

        public FrmItemSpec(string ItemCode = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(ItemCode))
            {
                TxtMatcode.Text = ItemCode;


                ItemSpec = SW.SWGet_Name("ItemCode", "Tbl_ItemSpecification", "ItemCode", ItemCode);

                if (ItemSpec != "")
                {
                    LoadData(ItemCode);
                }
                else
                {
                    LoadDataHeader(ItemCode);
                }
                string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                if (Sch == "1")
                {
                    if (TxtMatname.Text == "")
                    {
                        TxtMatname.Text = SW.SWGet_Name("PartName", "tbl_enquiryDt", "PartNo", TxtMatcode.Text);
                        TxtMainGroupcode.Text = "FG";
                        TxtMainGroupName.Text = "FINISHED GOODS";
                        TxtSubGroupcode.Text = "BLW";
                        TxtSubGroupname.Text = "BELLOWS";
                        Txtuom.Text = "NOS";
                    }
                }
            }

        }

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

        private void FrmMatSpec_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWTxtBoxReadonlyTrue(this);
                SW.SWGridColor(GrdMatSpec);
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWRowHeaderNo(GrdMatSpec);
                GrdMatSpec.Enabled = true;
                SW.SetFunctionalrights("Quality", "Item Specification");
                SW.SWFormButtonStatus(this, "");
                FillGrid();
              
                TxtMatcode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void LoadDataHeader(String ItemCode)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectItemSpeci(ItemCode, "LoadDataHd", "", "");
            if (dt.Rows.Count > 0)
            {

                TxtMatcode.Text = dt.Rows[0]["ItemCode"].ToString();
                TxtMatname.Text = dt.Rows[0]["ItemName"].ToString();

                TxtMainGroupName.Text = dt.Rows[0]["MainGroupName"].ToString();
                TxtMainGroupcode.Text = SW.SWGet_Name("MainGroup", "ViwItemCheck", "MainGroupName", dt.Rows[0]["MainGroupName"].ToString());

                TxtSubGroupname.Text = dt.Rows[0]["SubGroupName"].ToString();
                TxtSubGroupcode.Text = SW.SWGet_Name("SubGroup", "ViwItemCheck", "SubGroupName", dt.Rows[0]["SubGroupName"].ToString());
                Txtuom.Text = dt.Rows[0]["UOM"].ToString();
                GrdMatSpec.Focus();
            }

        }

        private void LoadData(String ItemCode)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectItemSpeci(ItemCode, "Select", "", "");
            if (dt.Rows.Count > 0)
            {

                TxtMatname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", ItemCode);
                TxtMainGroupcode.Text = dt.Rows[0]["MainGroupCode"].ToString();
                TxtMainGroupName.Text = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", TxtMainGroupcode.Text);
                TxtSubGroupcode.Text = dt.Rows[0]["SubGroupCode"].ToString();
                TxtSubGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtSubGroupcode.Text);
                Txtuom.Text = dt.Rows[0]["UOM"].ToString();
            }
            DisplayDtTable(TxtMatcode.Text, "Select");
            TbMatSpec.SelectedTab = Add;

            SW.SWFormButtonStatus(this, "Update");
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = true;
           
        }
        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.SelectItemSpeci("", "Fill", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                //    GrdOperation.Rows.Add();
                //    GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                //    GrdOperation.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdOperation.Rows[i].Cells[0].Value));
                //    GrdOperation.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdOperation.Rows[i].Cells[0].Value));
                //}
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.DataSource = DS;
                GrdOperation.Refresh();
            }
        }

        private void FrmMatSpec_KeyPress(object sender, KeyPressEventArgs e)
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();


            DataTable DeleteDtData = new DataTable();
            DeleteDtData = BL.SelectItemSpeci(TxtMatcode.Text, "Delete", "", "");
          
            for (int i = 0; i < GrdMatSpec.RowCount - 1; i++)
            {
                //DtInsert = BL.ItemSpecifi(TxtMatcode.Text, TxtMainGroupcode.Text,TxtSubGroupcode.Text, Txtuom.Text,Convert.ToString(GrdMatSpec.Rows[i].Cells[1].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[2].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[3].Value),
                //Convert.ToString(GrdMatSpec.Rows[i].Cells[4].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[5].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[6].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[7].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[8].Value),
                //SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, Convert.ToInt32(i + 1), Convert.ToString(GrdMatSpec.Rows[i].Cells[0].Value));

                DtInsert = BL.ItemSpecifi(TxtMatcode.Text, TxtMainGroupcode.Text, TxtSubGroupcode.Text, Txtuom.Text, Convert.ToString(GrdMatSpec.Rows[i].Cells[1].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[2].Value), "-",
               Convert.ToString(GrdMatSpec.Rows[i].Cells[4].Value), "+", Convert.ToString(GrdMatSpec.Rows[i].Cells[6].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[7].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[8].Value),
               SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, Convert.ToInt32(i + 1), Convert.ToString(GrdMatSpec.Rows[i].Cells[0].Value), Convert.ToString(GrdMatSpec.Rows[i].Cells[9].Value));
        
            }

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "Item Specification");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                TxtMatcode.ReadOnly = true;
                GrdMatSpec.Rows.Clear();
                SW.SWCntrlsClear(this);
                FillGrid();
                TxtMatcode.Focus();
                BtnSubmit.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MaterialSpec":
                        //SW.SWComSearch("select Distinct a.ItemCode,b.ItemName,a.MainGroupCode,MainGroupName, a.SubGroupCode,SubGroupName, a.UOM from Tbl_ItemSpecification a,tbl_itemhd b,Tbl_MainGroup c,Tbl_ItemSubGroup d where a.ItemCode=b.ItemCode and a.MainGroupCode=c.MainGroupCode and a.SubGroupCode=d.SubGroupCode ", "MaterialSpec", "ItemCode", "ItemName", this, "where", "Material Code", "Material Name", "Asc", "GroupCode", "Group Code", "GroupName", "Group Name", "UOM", "UOM", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_FlowProcessHd a,Tbl_ItemHd b where a.Itemcode=b.ItemCode", "FlowPartNo", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select Distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ItemSpecification a,tbl_itemhd b where a.ItemCode=b.ItemCode", "MaterialSpec", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Material":
                        //SW.SWComSearch("select distinct ItemCode,ItemName,MainGroup,MainGroupName,SubGroup,SubGroupName,UOM from Tbl_ItemHd a,Tbl_MainGroup b,Tbl_ItemSubGroup c where a.MainGroup=b.MainGroupCode and a.SubGroup=c.SubGroupCode  and a.MainGroup=c.MainGroupCode and ItemCode not in (Select ItemCode from Tbl_ItemSpecification)", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "MainGroup", "Group Code", "MainGroupName", "Group Name", "SubGroup", "Sub Group Code", "SubGroupName", "Sub Group Name", "UOM", "UOM", "", 0, "");
                        SW.SWComSearch("select ItemCode,ItemName,MainGroupName,SubGroupName,UOM,CustomerPartNo from ViwItemCheck ", "Material", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "MainGroupName", "MainGroup Name", "SubGroupName", "SubGroup Name", "UOM", "UOM", "CustomerPartNo", "CustomerPart No", "", "", "", 0, "");

                        break;

                    case "Character":
                        SW.SWComSearch("select distinct Characterstics from Tbl_ItemSpecification", "Character", "Characterstics", "", this, "", "Characterstics", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MethodCheck":
                        SW.SWComSearch("select distinct MethodCheck from Tbl_ItemSpecification", "MethodCheck", "MethodCheck", "", this, "", "Method Of Check", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "MaterialSpec":
                        TxtSMaterialCode.Text = FrmView.listvar;
                        break;

                    case "Material":
                       //select ItemCode,ItemName,MainGroupName,SubGroupName,UOM,CustomerPartNo from ViwItemCheck 
                        TxtMatcode.Text = FrmView.listvar;
                        TxtMatname.Text = FrmView.ListSubVar;
                        //TxtMainGroupcode.Text = FrmView.ListSubVar1;
                        //TxtMainGroupName.Text = SW.SWGet_Name("MainGroup", "ViwItemCheck", "MainGroupName", FrmView.ListSubVar1);
                        
                        TxtMainGroupName.Text = FrmView.ListSubVar1;
                        TxtMainGroupcode.Text = SW.SWGet_Name("MainGroup", "ViwItemCheck", "MainGroupName", FrmView.ListSubVar1);

                        TxtSubGroupname.Text = FrmView.ListSubVar2;
                        TxtSubGroupcode.Text = SW.SWGet_Name("SubGroup", "ViwItemCheck", "SubGroupName", FrmView.ListSubVar2);
                    //FrmView.ListSubVar3;
                        Txtuom.Text = FrmView.ListSubVar3;
                        GrdMatSpec.Focus();
                        break;

                    case "Character":
                        int RowCount = GrdMatSpec.RowCount;
                        if ((GrdMatSpec.CurrentCell.RowIndex + 1) == RowCount)
                        {

                            RowCount = GrdMatSpec.RowCount;
                            GrdMatSpec.Rows.Add();
                            GrdMatSpec.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdMatSpec.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdMatSpec.Rows[RowCount - 1].Cells[3].Value = "-";
                            GrdMatSpec.Rows[RowCount - 1].Cells[5].Value = "+";
                            GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            GrdMatSpec.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdMatSpec.CurrentRow.Cells[2].Selected = true;
                            GrdMatSpec.CurrentRow.Cells[3].Value = "-";
                            GrdMatSpec.CurrentRow.Cells[5].Value = "+";
                            GrdMatSpec.CurrentCell = GrdMatSpec.CurrentRow.Cells[1];
                        }
                        break;

                    case "MethodCheck":
                        RowCount = GrdMatSpec.RowCount;
                        if ((GrdMatSpec.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdMatSpec.RowCount;
                            GrdMatSpec.Rows.Add();
                            GrdMatSpec.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                            GrdMatSpec.Rows[RowCount].Cells[1].Selected = true;
                            GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount].Cells[1];
                        }
                        else
                        {
                            RowCount = GrdMatSpec.RowCount;
                            GrdMatSpec.CurrentRow.Cells[8].Value = FrmView.listvar;
                            GrdMatSpec.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdMatSpec.CurrentCell = GrdMatSpec.Rows[RowCount - 1].Cells[1];
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String MaterialCode, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectItemSpeci(MaterialCode, "Select", "", "");
                if (DT.Rows.Count > 0)
                {
                    GrdMatSpec.Rows.Clear();
                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        GrdMatSpec.Rows.Add();
                        GrdMatSpec.Rows[i].Cells[0].Value = DT.Rows[i]["Type"].ToString();
                        GrdMatSpec.Rows[i].Cells[1].Value = DT.Rows[i]["Characterstics"].ToString();
                        GrdMatSpec.Rows[i].Cells[2].Value = DT.Rows[i]["Specification"].ToString();
                       // GrdMatSpec.Rows[i].Cells[3].Value = DT.Rows[i]["Tolmin"].ToString();
                        GrdMatSpec.Rows[i].Cells[3].Value = "-";
                        GrdMatSpec.Rows[i].Cells[4].Value = DT.Rows[i]["Tolerancemin"].ToString();
                        GrdMatSpec.Rows[i].Cells[5].Value = "+";
                        //GrdMatSpec.Rows[i].Cells[5].Value = DT.Rows[i]["Tolmax"].ToString();
                        GrdMatSpec.Rows[i].Cells[6].Value = DT.Rows[i]["Tolerancemax"].ToString();
                        GrdMatSpec.Rows[i].Cells[7].Value = DT.Rows[i]["Criticality"].ToString();
                        GrdMatSpec.Rows[i].Cells[8].Value = DT.Rows[i]["MethodCheck"].ToString();
                        GrdMatSpec.Rows[i].Cells[9].Value = DT.Rows[i]["Frequency"].ToString();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatSpec_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Quality", "Item Specification");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_ItemSpecification", "ItemCode", TxtMatcode.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdMatSpec))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Quality", "Item Specification");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdMatSpec.Rows.Clear();
                    SW.SWCntrlsClear(this);                 
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtMatcode.Focus();
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSMaterialCode.Clear();
                //FillGrid();
                DataTable DS = new DataTable();
                DS = BL.SelectItemSpeci("", "ShowAll", "", "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                   
                    GrdOperation.AutoGenerateColumns = false;
                    GrdOperation.DataSource = DS;
                    SW.SWRowHeaderNo(GrdOperation);
                }
                else
                {
                    GrdOperation.DataSource = DS;
                    GrdOperation.Refresh();
                }
                TxtSMaterialCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatSpec.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    FrmView FrmV = new FrmView(this,"ItemSpecification");
                    FrmV.Show(this);
                }
                else if (GrdMatSpec.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    FrmView FrmV = new FrmView(this,"ItemSpecification");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatSpec.CurrentCell.ColumnIndex == 1)
                {
                    lblhelp1.Visible = true;
                }
                else if (GrdMatSpec.CurrentCell.ColumnIndex == 8)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdMatSpec.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                lblInsRow.Visible = true;
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                lblInsRow.Visible = false;
                lblhelp1.Visible = false;
               
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMatSpec, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdMatSpec.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character");
                        FrmView FrmV = new FrmView(this,"ItemSpecification");
                        FrmV.Show(this);
                    }
                    else if (GrdMatSpec.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        FrmView FrmV = new FrmView(this,"ItemSpecification");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdMatSpec);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMatSpec.Rows.Insert(GrdMatSpec.CurrentRow.Index, DataGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatSpec);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction != "Update")
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction != "Update")
                {
                    SW.VisibleF1Hlp(lbls1, lblhelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction != "Update")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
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

        private void TxtMatcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction != "Update")
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatcode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MaterialSpec");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSMaterialCode, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MaterialSpec");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MaterialSpec");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this,"ItemSpecification");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMaterialCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMaterialCode.Text != "")
                {
                    //GrdOperation.Rows.Clear();
                    DataTable DS = new DataTable();
                    DS = BL.SelectItemSpeci(TxtSMaterialCode.Text, "TextChange", "", "");
                    int row = DS.Rows.Count;
                    if (row > 0)
                    {
                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdOperation.Rows.Add();
                        //    GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                        //    GrdOperation.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdOperation.Rows[i].Cells[0].Value));
                        //    GrdOperation.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdOperation.Rows[i].Cells[0].Value));
                        //}
                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS;
                        SW.SWRowHeaderNo(GrdOperation);
                    }
                    else
                    {
                        GrdOperation.DataSource = DS;
                        GrdOperation.Refresh();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Quality", "Item Specification");
                        StrAction = "Update";
                        TxtMatcode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        TxtMatname.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);

                        DataTable dt = new DataTable();
                        dt = BL.SelectItemSpeci(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Select", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            //TxtMatname.Text = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", TxtMainGroupcode.Text);
                            
                            TxtMainGroupcode.Text = dt.Rows[0]["MainGroupCode"].ToString();
                            TxtMainGroupName.Text = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", TxtMainGroupcode.Text);
                            TxtSubGroupcode.Text = dt.Rows[0]["SubGroupCode"].ToString();
                            TxtSubGroupname.Text = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", TxtSubGroupcode.Text);
                            Txtuom.Text = dt.Rows[0]["UOM"].ToString();
                        }
                        DisplayDtTable(TxtMatcode.Text, "Select");
                        TbMatSpec.SelectedTab = Add;

                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Text = "&Update";
                        BtnSubmit.Enabled = true;
                        TxtMatcode.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Quality", "Item Specification");
                        StrAction = "Delete";
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectItemSpeci(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Delete", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSMaterialCode.Clear();
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbMatSpec_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbMatSpec.SelectedTab.Text == "Edit")
                {
                    GrdMatSpec.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("Quality", "Item Specification");
                  
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdMatSpec.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatSpec_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

     
    }
}

