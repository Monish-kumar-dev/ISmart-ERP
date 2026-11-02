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
    public partial class FrmProductDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, GroupCode="", TmpInc;
        String Item;
        DataTable dt = new DataTable();
        int Alpha1, Alpha2;
        int Alphachk1, Alphachk2;
        int RevisionNo;
        String OperationCode;
        string MainCode1 = "";
        public FrmProductDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void FrmVendor_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GridProduct);
                SW.SWRowHeaderNo(GridProduct);
                StrAction = "Save";
                SW.SWFormColor(this);
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                chkRev.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                
                TxtCategory.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AutoItemCode()
        {
            if (StrAction == "Save")
            {
                if (TxtGroup.Text != "")
                {
                    Alpha1 = 0;
                    Alpha2 = 0;
                    string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                    String Albhapet2 = Convert.ToString(alpha[Alpha2]);
                    String Albhapet1 = Convert.ToString(alpha[Alpha1]);

                    string TmpStr;
                    dt = BL.SelectProduct("", "Code",TxtCategory.Text,TxtGroup.Text);
                    if(dt.Rows.Count>=0)
                    {
                        TmpStr = dt.Rows[0]["IncNo"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "0001";
                            OperationCode = GroupCode + TxtCategory.Text + "-" + TxtGroup.Text + TmpInc;
                            Txtproductcode.Text = OperationCode.ToString() + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
                            OperationCode = GroupCode + TxtCategory.Text + "-" + TxtGroup.Text + TmpInc;
                            Txtproductcode.Text = OperationCode.ToString() + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                        }
                    }
                    SW.SwotConnection().Close();
                }
            }
        }

        private void FrmVendor_KeyPress(object sender, KeyPressEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Product":

                    string sql = "Select *  from (Select   a.ProductCode,a.ProductName  from tbl_producthd a,(select MainCode,max(RevNo) RevNo  from tbl_producthd  Group by  MainCode) as b where a.MainCode=b.MainCode and a.RevNo=b.RevNo) as a";
                    SW.SWComSearch(sql, "Product", "a.ProductCode", "a.ProductName", this, "", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Category":
                    SW.SWComSearch("select distinct CategoryCode,CategoryName from Tbl_Category", "Category", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Group":
                    SW.SWComSearch("select distinct GroupCode,GroupName from Tbl_GroupCode", "Group", "GroupCode", "GroupName", this, "", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "UOM":
                    SW.SWComSearch("select distinct UOMCode,UOMName from Tbl_UOM", "UOM", "UOMCode", "UOMName", this, "", "UOM Code", "UOM Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Product":
                    TxtSCategory.Text = FrmView.listvar;
                    break;

                case "Category":
                    TxtCategory.Text = FrmView.listvar;
                    TxtGroup.Focus();
                    break;

                case "Group":
                    TxtGroup.Text = FrmView.listvar;
                    TxtProductName.Focus();
                    break;

                case "UOM":
                    TxtUom.Text = FrmView.listvar;
                    break;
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
            string items = Txtproductcode.Text;
            //string item1 = items.Remove(items.Length - 3);

            string ChkRevFlag = "0";

            if (chkRev.Checked == true)
            {
                ChkRevFlag = "1";
            }
            else
            {
                ChkRevFlag = "0";
                RevisionNo = 0;
                
            }

           

            if (BtnSubmit.Text == "&Submit")
            {
                dt = BL.Product(TxtCategory.Text, TxtGroup.Text, items, TxtProductName.Text, TxtUom.Text, TxtCost.Text, TxtMinQty.Text, TxtMaxQty.Text, TxtReQty.Text, TxtOrdQty.Text, TxtComName.Text, TxtTarNo.Text, CobExDuty.Text, CobTax.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TmpInc, Alpha1, Alpha2, TxtReason.Text,ChkRevFlag,RevisionNo,txtRevDate.Text,Txtproductcode.Text);
            }
            else
            {

                if (chkRev.Checked == false)
                {
                    MainCode1 = SW.SWGetTblFld("MainCode", "tbl_producthd", "ProductCode", Txtproductcode.Text, "", "", "", "");
                }
                
                dt = BL.Product(TxtCategory.Text, TxtGroup.Text, items, TxtProductName.Text, TxtUom.Text, TxtCost.Text, TxtMinQty.Text, TxtMaxQty.Text, TxtReQty.Text, TxtOrdQty.Text, TxtComName.Text, TxtTarNo.Text, CobExDuty.Text, CobTax.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, "", Alphachk1, Alphachk2, TxtReason.Text, ChkRevFlag,RevisionNo,txtRevDate.Text,MainCode1);
            
            }
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid();
                chkRev.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                TxtCategory.Focus();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

     
        public void DisplayHeaderTable(String ItemCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectProduct(ItemCode, "SelectHd","","");
            if (dt.Rows.Count > 0)
            {
                TxtCategory.Text = dt.Rows[0]["Category"].ToString();
                TxtGroup.Text = dt.Rows[0]["GroupCode"].ToString();
                Txtproductcode.Text = dt.Rows[0]["ProductCode"].ToString();
                TxtProductName.Text = dt.Rows[0]["ProductName"].ToString();
                TxtUom.Text = dt.Rows[0]["UOM"].ToString();
                TxtCost.Text = dt.Rows[0]["Cost"].ToString();
                TxtMinQty.Text = dt.Rows[0]["MinStockQty"].ToString();
                TxtMaxQty.Text = dt.Rows[0]["MaxStockQty"].ToString();
                TxtReQty.Text = dt.Rows[0]["ReLevelQty"].ToString();
                TxtOrdQty.Text = dt.Rows[0]["MinOrderQty"].ToString();
                TxtComName.Text = dt.Rows[0]["CommodityName"].ToString();
                TxtTarNo.Text = dt.Rows[0]["TariffNo"].ToString();
                CobExDuty.Text = dt.Rows[0]["ExciseDuty"].ToString();
                CobTax.Text = dt.Rows[0]["Tax"].ToString();
                
                
                //int Alpha1 = Convert.ToInt32(dt.Rows[0]["Alpha1"].ToString());
                //int Alpha2 = Convert.ToInt32(dt.Rows[0]["Alpha2"].ToString());
                //string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                //String Albhapet2 = Convert.ToString(alpha[Alpha2]);
                //String Albhapet1 = Convert.ToString(alpha[Alpha1]);
                //Txtproductcode.Text = Item + "-" + Albhapet1 + Albhapet2;
                //TxtReason.Text = dt.Rows[0]["Reason"].ToString();

            }
        }

        private void FrmVendor_FormClosing(object sender, FormClosingEventArgs e)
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
                BtnCancel_Click("Cancel", e);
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

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Product");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSCategory, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                    FrmV.Show(this);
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

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCategory.Text != "")
                {
                    GridProduct.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectProduct(TxtSCategory.Text, "SelectHd","","");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GridProduct.Rows.Add();
                            GridProduct.Rows[i].Cells[0].Value = dt.Rows[i]["ProductCode"].ToString();
                            GridProduct.Rows[i].Cells[1].Value = dt.Rows[i]["ProductName"].ToString();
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    chkRev.Visible = false;
                    LblReason.Visible = false;
                    TxtReason.Visible = false;
                    TxtCategory.Focus();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCategory.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FillGrid()
        {
            GridProduct.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectProduct("", "Fill","","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridProduct.Rows.Add();
                    GridProduct.Rows[i].Cells[0].Value = dt.Rows[i]["ProductCode"].ToString();
                    GridProduct.Rows[i].Cells[1].Value = dt.Rows[i]["ProductName"].ToString();
                }
            }
        }

        private void TbCtrlSupplier_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSupplier.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                    }
                }
                if (TbCtrlSupplier.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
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

        private void GridSupplier_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridProduct.CurrentRow.Cells[0].Value) != "")
                {
                    if (GridProduct.CurrentCell.ColumnIndex == 2)
                    {
                        //FrmVendor_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtProductName.Text = Convert.ToString(GridProduct.CurrentRow.Cells[1].Value);
                        Item = Convert.ToString(GridProduct.CurrentRow.Cells[0].Value);
                        DisplayHeaderTable(Convert.ToString(GridProduct.CurrentRow.Cells[0].Value), "SelectHd");
                        TbCtrlSupplier.SelectedTab = Add;
                        TxtGroup.Focus();
                        chkRev.Visible = true;
                        LblReason.Visible = true;
                        TxtReason.Visible = true;
                       
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GridProduct.CurrentCell.ColumnIndex == 3)
                    {
                       // FrmVendor_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectProduct(Convert.ToString(GridProduct.CurrentRow.Cells[0].Value),"Delete", "", "");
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
                            FillGrid();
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

        private void GridSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridProduct);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupplier_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridProduct);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmVendor_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

                MdlAuto.StrDelete = "1";
                MdlAuto.StrUpate = "1";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Category");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                    FrmV.Show(this);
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

        private void TxtGroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Group");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                    FrmV.Show(this);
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

        private void TxtUom_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("UOM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Product");
                    FrmV.Show(this);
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

        private void TxtCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtCost.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMinQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtMinQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaxQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtMaxQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtReQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOrdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtOrdQty.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_TextChanged(object sender, EventArgs e)
        {
        }

        private void TxtGroup_TextChanged(object sender, EventArgs e)
        {
            AutoItemCode();
        }

        private void chkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                String Albhapet2;
                String Albhapet1;
              
                txtRevNo.Text = "";
                txtRevDate.Text = "";
                 

                string alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
                if (chkRev.Checked == true)
                {
                    if (chkRev.Checked == true)
                    {

                        MainCode1 = SW.SWGetTblFld("MainCode", "tbl_producthd", "ProductCode", Txtproductcode.Text, "", "", "", "");
                        RevisionNo = SW.SWGetMaxCode("tbl_producthd", "RevNo", "", "MainCode", MainCode1, "");
                        txtRevNo.Text = RevisionNo.ToString();
                        txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        
                        Alphachk2 = SW.SWGetMaxCode("tbl_producthd", "Alpha2", "", "ProductCode", Item, "");
                        LblReason.Visible = true;
                        TxtReason.Visible = true;
                        
                    }
                }
                else
                {
                    Alphachk2 = SW.SWGetMaxCode("tbl_producthd", "Alpha2", "", "ProductCode", Item, "");
                    Alphachk2--;
                    LblReason.Visible = false;
                    TxtReason.Visible = false;
                   
                    MainCode1 = SW.SWGetTblFld("MainCode", "tbl_producthd", "ProductCode", Txtproductcode.Text, "", "", "", "");
                }
                if (Alphachk2 < 26)
                {
                    Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                    Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                    Txtproductcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                }
                else
                {
                    Alphachk1 = Alphachk1 + 1;
                    Alphachk2 = 0;
                    Albhapet2 = Convert.ToString(alpha[Alphachk2]);
                    Albhapet1 = Convert.ToString(alpha[Alphachk1]);
                    Txtproductcode.Text = Item.Remove(Item.Length - 3) + "-" + Albhapet1.ToString() + Albhapet2.ToString();
                }
                SW.SwotConnection().Close();
            }
        }
    }
}
   
    
